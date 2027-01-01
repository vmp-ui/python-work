# -*- coding: utf-8 -*-
"""
工程進度紀錄系統 V3.3（雙向同步版）
與 V3.1 / V3.2 分開保存，保留原本全部功能，新增：
1. 首次啟動自動建立永久「升級前原始備份」，不直接覆蓋原始資料庫
2. 無痛補齊 cloud_id（唯一 ID）與 updated_at（台灣時區 UTC+8）欄位，保留既有全部紀錄
3. 每次同步前自動備份 SQLite（滾動保留最新 10 份）
4. 以 Google Sheets 為主資料來源的雙向同步（含手機新增紀錄拉回、修改時間比對）
5. 時間相同但內容不同時「絕不覆蓋」，列入衝突清單視窗並存檔供人工確認
6. 支援右鍵快速切換狀態（完成 / 未完成 / 缺失）並即時更新 updated_at
"""

import sqlite3
import sys
import threading
import tkinter as tk
from contextlib import closing
from datetime import date
from pathlib import Path
from tkinter import ttk, messagebox, filedialog, simpledialog

from cloud_sync_v3_3 import (
    BACKUP_DIR,
    backup_sqlite_db,
    compute_and_execute_two_way_sync,
    load_spreadsheet_id,
    normalize_timestamp,
    open_google_worksheet,
    save_spreadsheet_id,
    taiwan_now,
    taiwan_now_str,
)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    raise SystemExit("缺少 openpyxl，請先在終端機執行：pip install openpyxl")

# ───────────── 常數 ─────────────
if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).resolve().parent
else:
    APP_DIR = Path(__file__).resolve().parent
DB_PATH = APP_DIR / "工程進度紀錄.db"

STATUSES = ["完成", "未完成", "缺失"]
STATUS_COLORS = {"完成": "#218838", "未完成": "#d18b00", "缺失": "#c0392b"}
FLOORS = [f"{n}樓" for n in range(1, 15)] + ["RF樓"]

FONT = "Microsoft JhengHei UI"
BG = "#f3f5f8"
NAVY = "#17365d"


# ───────────── 資料層 ─────────────
def db_execute(sql, params=(), many=False, fetch=False, db_path: Path = DB_PATH):
    """統一的資料庫存取：確實關閉連線，並在成功時自動 commit。"""
    with closing(sqlite3.connect(db_path)) as conn:
        with conn:
            cur = conn.executemany(sql, params) if many else conn.execute(sql, params)
            return cur.fetchall() if fetch else None


def init_and_migrate_db(
    db_path: Path = DB_PATH,
    backup_dir: Path = BACKUP_DIR,
) -> dict:
    """
    安全初始化與無痛升級 SQLite 資料庫：
    - 若偵測到舊版資料表缺少 cloud_id / updated_at，會先建立「永久升級前原始備份」再執行 ALTER TABLE。
    - 既有紀錄逐筆回填 PY-0001 格式 cloud_id 與標準台灣時間 updated_at，絕不刪除或覆蓋原始內容。
    """
    existed_before = db_path.exists()
    db_execute(
        """
        CREATE TABLE IF NOT EXISTS records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            record_date TEXT NOT NULL,
            floor TEXT NOT NULL,
            room TEXT NOT NULL,
            note TEXT NOT NULL,
            status TEXT NOT NULL,
            created_at TEXT NOT NULL
        )
        """,
        db_path=db_path,
    )

    cols = {
        row[1]
        for row in db_execute("PRAGMA table_info(records)", fetch=True, db_path=db_path)
    }
    needs_migration = ("cloud_id" not in cols) or ("updated_at" not in cols)
    pre_upgrade_backup = None

    if needs_migration and existed_before:
        # max_rolling=0 代表永久保留，不會被滾動清理刪除
        pre_upgrade_backup = backup_sqlite_db(
            db_path,
            backup_dir=backup_dir,
            prefix="工程進度紀錄_升級前原始備份",
            max_rolling=0,
        )

    if "cloud_id" not in cols:
        db_execute("ALTER TABLE records ADD COLUMN cloud_id TEXT", db_path=db_path)
    if "updated_at" not in cols:
        db_execute("ALTER TABLE records ADD COLUMN updated_at TEXT", db_path=db_path)

    # 逐筆回填既有紀錄的 cloud_id 與 updated_at
    rows = db_execute(
        "SELECT id, created_at, cloud_id, updated_at FROM records ORDER BY id ASC",
        fetch=True,
        db_path=db_path,
    )
    backfill_updates = []
    for rid, created_at, cloud_id, updated_at in rows:
        new_cid = cloud_id if (cloud_id and str(cloud_id).strip()) else f"PY-{int(rid):04d}"
        new_upd = (
            normalize_timestamp(updated_at)
            if (updated_at and str(updated_at).strip())
            else normalize_timestamp(created_at)
        )
        if new_cid != cloud_id or new_upd != updated_at:
            backfill_updates.append((new_cid, new_upd, rid))

    if backfill_updates:
        db_execute(
            "UPDATE records SET cloud_id = ?, updated_at = ? WHERE id = ?",
            backfill_updates,
            many=True,
            db_path=db_path,
        )

    db_execute(
        "CREATE UNIQUE INDEX IF NOT EXISTS idx_records_cloud_id ON records(cloud_id)",
        db_path=db_path,
    )

    total_rows = db_execute("SELECT COUNT(*) FROM records", fetch=True, db_path=db_path)[0][0]
    return {
        "migrated": needs_migration,
        "backup_path": str(pre_upgrade_backup) if pre_upgrade_backup else None,
        "backfilled_count": len(backfill_updates),
        "total_rows": total_rows,
    }


def fetch_all_records_dict(db_path: Path = DB_PATH) -> list[dict]:
    """讀取本機全部紀錄供雙向同步使用。"""
    rows = db_execute(
        """SELECT id, cloud_id, record_date, floor, room, note, status, created_at, updated_at
           FROM records ORDER BY id ASC""",
        fetch=True,
        db_path=db_path,
    )
    return [
        {
            "id": r[0],
            "cloud_id": r[1] or f"PY-{int(r[0]):04d}",
            "record_date": r[2],
            "floor": r[3],
            "room": r[4],
            "note": r[5],
            "status": r[6],
            "created_at": r[7],
            "updated_at": r[8] or normalize_timestamp(r[7]),
        }
        for r in rows
    ]


def apply_local_sync_changes(
    to_insert: list[dict],
    to_update: list[dict],
    db_path: Path = DB_PATH,
) -> tuple[int, int]:
    """在單一 SQLite 交易內套用雲端拉回的新增與更新。"""
    with closing(sqlite3.connect(db_path)) as conn:
        with conn:
            for item in to_insert:
                conn.execute(
                    """INSERT INTO records
                       (record_date, floor, room, note, status, created_at, cloud_id, updated_at)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                    (
                        item["record_date"],
                        item["floor"],
                        item["room"],
                        item["note"],
                        item["status"],
                        item["created_at"],
                        item["cloud_id"],
                        item["updated_at"],
                    ),
                )
            for item in to_update:
                conn.execute(
                    """UPDATE records
                       SET record_date = ?, floor = ?, room = ?, note = ?, status = ?, updated_at = ?
                       WHERE id = ?""",
                    (
                        item["record_date"],
                        item["floor"],
                        item["room"],
                        item["note"],
                        item["status"],
                        item["updated_at"],
                        item["local_id"],
                    ),
                )
    return len(to_insert), len(to_update)


# ───────────── 工具函式（統一台灣時區） ─────────────
def roc_today():
    t = taiwan_now().date()
    return f"{t.year - 1911}/{t.month:02d}/{t.day:02d}"


def normalize_roc_date(value):
    """驗證民國日期並統一為 YYY/MM/DD；格式錯誤回傳 None。"""
    try:
        y, m, d = map(int, value.strip().replace("-", "/").split("/"))
        if y < 1:
            return None
        date(y + 1911, m, d)
        return f"{y}/{m:02d}/{d:02d}"
    except (ValueError, TypeError):
        return None


def floor_sort_key(value):
    value = str(value).strip().upper()
    if value == "RF樓":
        return (15, "")
    if value.endswith("樓") and value[:-1].isdigit():
        return (int(value[:-1]), "")
    return (99, value)


# ───────────── 主程式 ─────────────
class ProgressApp:
    def __init__(self, root):
        self.root = root
        self.root.title("個人工程進度紀錄系統 V3.3（雙向同步版）")
        self.root.geometry("1120x720")
        self.root.minsize(940, 620)
        self.root.configure(bg=BG)

        self.date_var = tk.StringVar(value=roc_today())
        self.floor_var = tk.StringVar()
        self.room_var = tk.StringVar()
        self.note_var = tk.StringVar()
        self.status_var = tk.StringVar(value="未完成")
        self.is_syncing = False

        self.setup_style()
        self.build_ui()
        self.refresh_records()

    # ── 樣式 ──
    def setup_style(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview", rowheight=30, font=(FONT, 10))
        style.configure("Treeview.Heading", font=(FONT, 10, "bold"))
        style.configure("TButton", font=(FONT, 10), padding=7)
        style.configure("TLabel", font=(FONT, 10))
        style.configure("TLabelframe.Label", font=(FONT, 11, "bold"))

    # ── 介面 ──
    def build_ui(self):
        self.build_header()
        body = tk.Frame(self.root, bg=BG, padx=18, pady=16)
        body.pack(fill="both", expand=True)
        self.build_form(body)
        self.build_summary(body)
        self.build_toolbar(body)
        self.build_list(body)

    def build_header(self):
        header = tk.Frame(self.root, bg=NAVY, height=76)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="個人工程進度紀錄系統", bg=NAVY, fg="white",
                 font=(FONT, 21, "bold")).pack(side="left", padx=24, pady=18)
        tk.Label(header, text="V3.3（Google Sheets 雙向同步）", bg=NAVY, fg="#dce6f1",
                 font=("Arial", 10)).pack(side="right", padx=24)

    def build_form(self, parent):
        form = ttk.LabelFrame(parent, text="新增施工紀錄", padding=14)
        form.pack(fill="x", pady=(0, 12))

        fields = tk.Frame(form)
        fields.pack(fill="x")
        specs = [
            ("日期（民國）", self.date_var, 10, 1, False),
            ("樓層", self.floor_var, 7, 1, True),
            ("位置", self.room_var, 7, 1, False),
            ("附註／施工內容", self.note_var, 34, 4, False),
        ]
        for col, (label, var, width, weight, is_combo) in enumerate(specs):
            self.add_field(fields, label, var, width, col, weight, is_combo)

        status_frame = tk.Frame(form)
        status_frame.pack(fill="x", pady=(12, 2))
        tk.Label(status_frame, text="施工狀態：",
                 font=(FONT, 10, "bold")).pack(side="left")
        for status in STATUSES:
            ttk.Radiobutton(status_frame, text=status, value=status,
                            variable=self.status_var).pack(side="left", padx=(4, 14))
        ttk.Button(status_frame, text="新增紀錄",
                   command=self.add_record).pack(side="right")

        self.root.bind("<Return>", lambda e: self.add_record())

    def add_field(self, parent, label, variable, width, column, weight, is_combo):
        group = tk.Frame(parent)
        group.grid(row=0, column=column, sticky="ew", padx=(0, 12))
        parent.grid_columnconfigure(column, weight=weight)
        tk.Label(group, text=label, font=(FONT, 9)).pack(anchor="w", pady=(0, 5))
        if is_combo:
            ttk.Combobox(group, textvariable=variable, values=FLOORS,
                         state="readonly", width=width).pack(fill="x")
        else:
            ttk.Entry(group, textvariable=variable, width=width).pack(fill="x")

    def build_summary(self, parent):
        summary = tk.Frame(parent, bg=BG)
        summary.pack(fill="x", pady=(0, 12))
        self.count_labels = {}
        for status in STATUSES:
            card = tk.Frame(summary, bg="white", bd=1, relief="solid", padx=16, pady=10)
            card.pack(side="left", fill="x", expand=True, padx=(0, 10))
            tk.Label(card, text=status, bg="white", fg=STATUS_COLORS[status],
                     font=(FONT, 11, "bold")).pack(anchor="w")
            label = tk.Label(card, text="0 筆", bg="white", fg="#263238",
                             font=(FONT, 18, "bold"))
            label.pack(anchor="w", pady=(4, 0))
            self.count_labels[status] = label

    def build_toolbar(self, parent):
        bar = tk.Frame(parent, bg=BG)
        bar.pack(fill="x", pady=(0, 8))
        ttk.Button(bar, text="刪除選取紀錄",
                   command=self.delete_selected).pack(side="left")
        tk.Label(bar, text="（右鍵可快速切換狀態或刪除；同步前會自動備份）",
                 bg=BG, fg="#667085", font=(FONT, 9)).pack(side="left", padx=10)

        ttk.Button(bar, text="雲端設定",
                   command=self.configure_cloud).pack(side="right", padx=(6, 0))
        self.sync_btn = ttk.Button(bar, text="雙向同步",
                                   command=self.sync_two_way)
        self.sync_btn.pack(side="right", padx=(6, 0))
        ttk.Button(bar, text="匯出 Excel 報表",
                   command=self.export_excel).pack(side="right")

    def build_list(self, parent):
        listing = ttk.LabelFrame(parent, text="近期登錄紀錄", padding=10)
        listing.pack(fill="both", expand=True)

        columns = {
            "cloud_id": ("同步 ID", 115),
            "date": ("日期", 100),
            "floor": ("樓層", 80),
            "room": ("位置", 110),
            "note": ("附註／施工內容", 430),
            "status": ("狀態", 90),
        }
        self.tree = ttk.Treeview(listing, columns=list(columns),
                                 show="headings", selectmode="extended")
        for key, (label, width) in columns.items():
            self.tree.heading(key, text=label)
            self.tree.column(key, width=width, anchor="w" if key == "note" else "center")
        for status, color in STATUS_COLORS.items():
            self.tree.tag_configure(status, foreground=color)

        scrollbar = ttk.Scrollbar(listing, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.tree.bind("<Delete>", lambda e: self.delete_selected())

        # 右鍵選單：支援快速切換狀態（會更新台灣時區 updated_at）與刪除
        self.menu = tk.Menu(self.root, tearoff=0)
        for st in STATUSES:
            self.menu.add_command(
                label=f"標記為「{st}」",
                command=lambda s=st: self.update_selected_status(s),
            )
        self.menu.add_separator()
        self.menu.add_command(label="刪除選取紀錄", command=self.delete_selected)
        self.tree.bind("<Button-3>", self.show_context_menu)

    def show_context_menu(self, event):
        row = self.tree.identify_row(event.y)
        if row:
            if row not in self.tree.selection():
                self.tree.selection_set(row)
            self.menu.tk_popup(event.x_root, event.y_root)

    # ── 資料操作 ──
    def reset_form(self):
        self.date_var.set(roc_today())
        self.floor_var.set("")
        self.room_var.set("")
        self.note_var.set("")
        self.status_var.set("未完成")

    def add_record(self):
        record_date = normalize_roc_date(self.date_var.get())
        floor = self.floor_var.get().strip()
        room = self.room_var.get().strip()
        note = self.note_var.get().strip()
        status = self.status_var.get()

        if not record_date:
            messagebox.showwarning("資料檢查", "日期格式請使用民國年/月/日，例如 115/12/30。")
        elif floor not in FLOORS:
            messagebox.showwarning("資料檢查", "請從樓層下拉選單選擇 1樓至14樓或RF樓。")
        elif not room or not note:
            messagebox.showwarning("資料檢查", "位置及附註／施工內容不可空白。")
        elif status not in STATUSES:
            messagebox.showwarning("資料檢查", "請選擇施工狀態。")
        else:
            now_tw = taiwan_now_str()
            with closing(sqlite3.connect(DB_PATH)) as conn:
                with conn:
                    cur = conn.execute(
                        """INSERT INTO records
                           (record_date, floor, room, note, status, created_at, updated_at)
                           VALUES (?, ?, ?, ?, ?, ?, ?)""",
                        (record_date, floor, room, note, status, now_tw, now_tw),
                    )
                    new_id = cur.lastrowid
                    conn.execute(
                        "UPDATE records SET cloud_id = ? WHERE id = ?",
                        (f"PY-{int(new_id):04d}", new_id),
                    )
            self.reset_form()
            self.refresh_records()

    def update_selected_status(self, new_status: str):
        selected = self.tree.selection()
        if not selected:
            return
        now_tw = taiwan_now_str()
        db_execute(
            "UPDATE records SET status = ?, updated_at = ? WHERE id = ?",
            [(new_status, now_tw, int(iid)) for iid in selected],
            many=True,
        )
        self.refresh_records()

    def delete_selected(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo("刪除紀錄", "請先在清單中選取要刪除的紀錄。")
            return
        if not messagebox.askyesno(
                "確認刪除",
                f"確定要刪除選取的 {len(selected)} 筆紀錄嗎？\n（僅刪除本機紀錄，不會自動刪除雲端既有資料）",
                icon="warning"):
            return
        db_execute("DELETE FROM records WHERE id = ?",
                   [(int(iid),) for iid in selected], many=True)
        self.refresh_records()

    def fetch_records(self):
        """回傳 (id, cloud_id, 日期, 樓層, 位置, 附註, 狀態)。"""
        return db_execute(
            """SELECT id, cloud_id, record_date, floor, room, note, status
               FROM records ORDER BY id DESC""", fetch=True)

    def refresh_records(self):
        self.tree.delete(*self.tree.get_children())
        counts = dict.fromkeys(STATUSES, 0)
        for rid, *values in self.fetch_records():
            self.tree.insert("", "end", iid=str(rid),
                             values=values, tags=(values[-1],))
            counts[values[-1]] = counts.get(values[-1], 0) + 1
        for status in STATUSES:
            self.count_labels[status].config(text=f"{counts[status]} 筆")

    # ── Google Sheets 雙向同步（背景執行＋同步前自動備份） ──
    def configure_cloud(self):
        current = load_spreadsheet_id()
        raw = simpledialog.askstring(
            "雲端試算表設定",
            "請貼上 Google 試算表的完整網址，或試算表 ID：",
            initialvalue=current,
            parent=self.root,
        )
        if raw is None:
            return None
        try:
            saved_id = save_spreadsheet_id(raw)
            messagebox.showinfo("設定已儲存", f"試算表 ID 已儲存：\n{saved_id}")
            return saved_id
        except ValueError as exc:
            messagebox.showwarning("設定失敗", str(exc))
            return None

    def sync_two_way(self):
        if self.is_syncing:
            return

        sheet_id = load_spreadsheet_id()
        if not sheet_id:
            sheet_id = self.configure_cloud()
            if not sheet_id:
                return

        self.is_syncing = True
        self.sync_btn.config(state="disabled", text="雙向同步中...")

        def worker():
            try:
                backup_file = backup_sqlite_db(
                    DB_PATH,
                    backup_dir=BACKUP_DIR,
                    prefix="工程進度紀錄_同步前備份",
                    max_rolling=10,
                )
                local_records = fetch_all_records_dict(DB_PATH)
                ws = open_google_worksheet(sheet_id)
                result = compute_and_execute_two_way_sync(
                    local_records, ws, backup_dir=BACKUP_DIR
                )
                pulled_new, updated_local = apply_local_sync_changes(
                    result["to_insert_local"],
                    result["to_update_local"],
                    db_path=DB_PATH,
                )
                result["pulled_new"] = pulled_new
                result["updated_local"] = updated_local
                result["backup_file"] = backup_file.name if backup_file else "無"
                self.root.after(0, lambda: self._on_sync_done(result, None))
            except Exception as exc:
                err_msg = str(exc)
                self.root.after(0, lambda: self._on_sync_done(None, err_msg))

        threading.Thread(target=worker, daemon=True).start()

    def _on_sync_done(self, result, error_msg):
        self.is_syncing = False
        self.sync_btn.config(state="normal", text="雙向同步")
        if error_msg:
            messagebox.showerror("雙向同步失敗", error_msg)
            return

        self.refresh_records()
        conflicts = result["conflicts"]
        summary = (
            f"雙向同步完成（台灣時間 {result['synced_at']}）\n\n"
            f"同步前備份：{result['backup_file']}\n"
            f"推送新增至雲端：{result['pushed_to_cloud']} 筆\n"
            f"本機較新回寫雲端：{result['updated_cloud']} 筆\n"
            f"從雲端拉回本機：{result['pulled_new']} 筆\n"
            f"雲端較新更新本機：{result['updated_local']} 筆\n"
            f"內容一致略過：{result['skipped_same']} 筆\n"
            f"時間相同內容衝突（未覆蓋）：{len(conflicts)} 筆"
        )
        if conflicts:
            summary += f"\n\n衝突清單已存檔：\n{result['conflict_file']}"
            messagebox.showwarning("雙向同步完成（偵測到衝突）", summary)
            self._show_conflicts_window(conflicts)
        else:
            messagebox.showinfo("雙向同步完成", summary)

    def _show_conflicts_window(self, conflicts: list[dict]):
        """彈出衝突檢視視窗，讓使用者逐筆確認而不直接覆蓋。"""
        win = tk.Toplevel(self.root)
        win.title(f"同步衝突清單（共 {len(conflicts)} 筆未覆蓋）")
        win.geometry("760x420")
        txt = tk.Text(win, font=(FONT, 10), wrap="word", padx=12, pady=12)
        txt.pack(fill="both", expand=True)
        for idx, c in enumerate(conflicts, start=1):
            txt.insert(
                "end",
                f"【衝突 {idx}】ID：{c['cloud_id']} ｜ 修改時間：{c['updated_at']}\n"
                f"  本機：{c['local']['record_date']}｜{c['local']['floor']} {c['local']['room']}｜"
                f"{c['local']['status']}｜{c['local']['note']}\n"
                f"  雲端：{c['cloud']['work_date']}｜{c['cloud']['title']}｜"
                f"{c['cloud']['status']}｜{c['cloud']['content']}\n"
                f"  處理方式：已保留雙方原值，請人工確認後修改其中一端再重新同步。\n\n",
            )
        txt.config(state="disabled")

    # ── Excel 匯出（保留原有格式） ──
    def export_excel(self):
        records = [r[2:] for r in self.fetch_records()]  # 去掉 id 與 cloud_id
        if not records:
            messagebox.showwarning("無資料", "目前沒有紀錄可以匯出。")
            return

        path = filedialog.asksaveasfilename(
            title="匯出 Excel",
            defaultextension=".xlsx",
            initialfile=f"工程進度紀錄_{taiwan_now():%Y%m%d}.xlsx",
            filetypes=[("Excel 活頁簿", "*.xlsx")])
        if not path:
            return

        wb = Workbook()
        header_rows = self.build_summary_sheet(wb.active, records)

        headers = ["日期", "樓層", "位置", "附註／施工內容", "狀態"]
        sorted_records = sorted(
            records, key=lambda r: (floor_sort_key(r[1]), r[0], r[2], r[3]))
        self.build_data_sheet(wb.create_sheet("全部紀錄"), headers, sorted_records)
        for status in STATUSES:
            self.build_data_sheet(
                wb.create_sheet(status), headers,
                [r for r in sorted_records if r[4] == status])

        self.style_workbook(wb, header_rows)

        try:
            wb.save(path)
            messagebox.showinfo("匯出完成", f"Excel 已成功匯出：\n{path}")
        except PermissionError:
            messagebox.showerror("匯出失敗", "檔案可能正被 Excel 開啟，請關閉後再試。")
        except Exception as exc:
            messagebox.showerror("匯出失敗", f"發生錯誤：{exc}")

    @staticmethod
    def build_summary_sheet(ws, records):
        ws.title = "統計總覽"
        status_counts = dict.fromkeys(STATUSES, 0)
        floor_counts = {}
        for _, floor, _, _, status in records:
            status_counts[status] = status_counts.get(status, 0) + 1
            if status == "未完成":
                floor_counts[floor] = floor_counts.get(floor, 0) + 1

        ws.append(["工程進度紀錄統計"])
        ws.append(["匯出時間（台灣）", taiwan_now_str()])
        ws.append([])
        ws.append(["狀態", "筆數"])
        for status in STATUSES:
            ws.append([status, status_counts[status]])
        ws.append(["總計", len(records)])
        ws.append([])
        floor_header_row = ws.max_row + 1
        ws.append(["樓層", "未完成數量"])

        for floor in FLOORS:
            ws.append([floor, floor_counts.get(floor, 0)])
        for floor in sorted((f for f in floor_counts if f not in FLOORS),
                            key=floor_sort_key):
            ws.append([floor, floor_counts[floor]])
        return [4, floor_header_row]

    @staticmethod
    def build_data_sheet(ws, headers, rows):
        ws.append(headers)
        for row in rows:
            ws.append(list(row))

    @staticmethod
    def style_workbook(wb, summary_header_rows):
        header_fill = PatternFill("solid", fgColor="17365D")
        header_font = Font(color="FFFFFF", bold=True)
        center = Alignment(horizontal="center", vertical="center")
        wrap = Alignment(vertical="center", wrap_text=True)
        plain = Alignment(vertical="center")

        for ws in wb.worksheets:
            is_summary = ws.title == "統計總覽"
            header_rows = summary_header_rows if is_summary else [1]

            for row in ws.iter_rows():
                for cell in row:
                    cell.alignment = plain if is_summary else wrap
            for r in header_rows:
                ws.row_dimensions[r].height = 24
                for cell in ws[r]:
                    if cell.value is not None:
                        cell.fill, cell.font, cell.alignment = header_fill, header_font, center

            if is_summary:
                ws["A1"].font = Font(bold=True, size=14)
                ws.column_dimensions["A"].width = 22
                ws.column_dimensions["B"].width = 24
            else:
                ws.freeze_panes = "A2"
                for idx, width in enumerate([16, 12, 12, 48, 14], 1):
                    ws.column_dimensions[get_column_letter(idx)].width = width
                ws.auto_filter.ref = ws.dimensions


if __name__ == "__main__":
    init_and_migrate_db()
    root = tk.Tk()
    ProgressApp(root)
    root.mainloop()