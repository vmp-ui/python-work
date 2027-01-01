# -*- coding: utf-8 -*-
"""
雲端雙向同步模組 V3.3 (cloud_sync_v3_3.py)
專供「工程進度紀錄系統_V3.3.py」使用，與舊版 cloud_sync.py 完全分離保存。

核心機制：
1. 以 Google Sheets (Tasks 分頁) 為主資料來源，支援 Python SQLite <-> Google Sheets 雙向同步
2. 唯一 ID（cloud_id）配對 + 內容指紋雙層防重複檢查
3. 修改時間（updated_at，統一台灣時區 UTC+8）比對：
   - 雲端較新 -> 更新本機
   - 本機較新 -> 更新雲端
   - 時間相同但內容不同 -> 絕不直接覆蓋，列入衝突清單並輸出衝突紀錄檔
4. 同步前自動備份 SQLite（保留永久升級備份 + 最近 10 份滾動備份）
5. 所有寫入皆採 RAW 模式，不主動刪除任何一端既有資料
"""

import json
import re
import shutil
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

SHEET_NAME = "Tasks"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
TAIWAN_TZ = timezone(timedelta(hours=8))

if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).resolve().parent
else:
    APP_DIR = Path(__file__).resolve().parent

KEY_PATH = APP_DIR / "service_account.json"
CONFIG_PATH = APP_DIR / "sync_config.json"
BACKUP_DIR = APP_DIR / "backups"

LOCAL_TO_CLOUD_STATUS = {
    "完成": "已完成",
    "未完成": "待辦",
    "缺失": "待辦",
}


# ───────────── 時間與格式工具（統一台灣時區 UTC+8） ─────────────
def taiwan_now() -> datetime:
    """回傳台灣時區 (UTC+8) 目前時間。"""
    return datetime.now(TAIWAN_TZ)


def taiwan_now_str() -> str:
    """回傳標準台灣時間字串 YYYY-MM-DD HH:MM:SS。"""
    return taiwan_now().strftime("%Y-%m-%d %H:%M:%S")


def normalize_timestamp(value: str) -> str:
    """將任意 ISO 或空白分隔時間統一為 YYYY-MM-DD HH:MM:SS。"""
    s = str(value or "").strip().replace("T", " ")
    if len(s) >= 19:
        return s[:19]
    if len(s) == 10 and re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return f"{s} 00:00:00"
    return taiwan_now_str()


def roc_to_gregorian(roc_str: str) -> str:
    """民國年 YYY/MM/DD -> 西元年 YYYY-MM-DD。"""
    try:
        y, m, d = map(int, str(roc_str).strip().replace("-", "/").split("/"))
        return f"{y + 1911:04d}-{m:02d}-{d:02d}"
    except (ValueError, TypeError):
        return taiwan_now().strftime("%Y-%m-%d")


def gregorian_to_roc(greg_str: str) -> str:
    """西元年 YYYY-MM-DD -> 民國年 YYY/MM/DD。"""
    try:
        part = str(greg_str).strip()[:10].replace("/", "-")
        y, m, d = map(int, part.split("-"))
        roc_y = y - 1911
        if roc_y < 1:
            raise ValueError("invalid roc year")
        return f"{roc_y}/{m:02d}/{d:02d}"
    except (ValueError, TypeError):
        now = taiwan_now()
        return f"{now.year - 1911}/{now.month:02d}/{now.day:02d}"


def parse_title_to_floor_room(title: str) -> tuple[str, str]:
    """
    將雲端工作標題拆解為 (樓層, 位置)：
    - 若開頭符合「3樓 B12」或「RF樓 機房」，拆成 ("3樓", "B12") / ("RF樓", "機房")
    - 若為純個人待辦（如「整理本週會議紀錄」），歸類為 ("未分類", title)
    """
    clean = str(title or "").strip()
    match = re.match(r"^((?:\d+樓)|(?:RF樓))\s*(.*)$", clean, re.IGNORECASE)
    if match:
        floor = match.group(1).upper() if match.group(1).upper() == "RF樓" else match.group(1)
        room = match.group(2).strip() or "未標示位置"
        return floor, room
    return "未分類", (clean or "手機新增")


def cloud_status_to_local(cloud_status: str, cloud_note: str) -> str:
    """將雲端狀態與備註反轉為本機工程狀態（完成 / 未完成 / 缺失）。"""
    st = str(cloud_status or "").strip()
    note = str(cloud_note or "").strip()
    if st == "已完成":
        return "完成"
    if "[缺失]" in note:
        return "缺失"
    return "未完成"


def local_to_cloud_status_note(local_status: str) -> tuple[str, str]:
    """將本機狀態轉為 (雲端狀態, 雲端備註)。"""
    cloud_status = LOCAL_TO_CLOUD_STATUS.get(local_status, "待辦")
    cloud_note = "[缺失] 來源：工程進度紀錄" if local_status == "缺失" else "來源：工程進度紀錄"
    return cloud_status, cloud_note


def make_fingerprint(work_date: str, title: str, content: str) -> tuple[str, str, str]:
    """建立第二層防重複內容指紋。"""
    return (
        str(work_date or "").strip()[:10],
        re.sub(r"\s+", " ", str(title or "").strip()),
        re.sub(r"\s+", " ", str(content or "").strip()),
    )


# ───────────── 設定檔與備份工具 ─────────────
def extract_spreadsheet_id(text: str) -> str:
    """同時支援輸入完整 Google Sheets 網址或純試算表 ID。"""
    raw = str(text or "").strip()
    if not raw:
        return ""
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", raw)
    if match:
        return match.group(1)
    return raw.strip("/ ")


def load_spreadsheet_id(config_path: Path = CONFIG_PATH) -> str:
    if not config_path.exists():
        return ""
    try:
        data = json.loads(config_path.read_text(encoding="utf-8"))
        return extract_spreadsheet_id(data.get("spreadsheet_id", ""))
    except (OSError, ValueError):
        return ""


def save_spreadsheet_id(raw_value: str, config_path: Path = CONFIG_PATH) -> str:
    sheet_id = extract_spreadsheet_id(raw_value)
    if not sheet_id:
        raise ValueError("試算表網址或 ID 不可空白。")
    config_path.write_text(
        json.dumps({"spreadsheet_id": sheet_id}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return sheet_id


def get_service_account_email(key_path: Path = KEY_PATH) -> str:
    try:
        data = json.loads(key_path.read_text(encoding="utf-8"))
        return data.get("client_email", "")
    except (OSError, ValueError):
        return ""


def backup_sqlite_db(
    db_path: Path,
    backup_dir: Path = BACKUP_DIR,
    prefix: str = "工程進度紀錄_同步前備份",
    max_rolling: int = 10,
) -> Path | None:
    """
    完整複製備份 SQLite 資料庫。
    - 當 max_rolling > 0 時，只針對同 prefix 的滾動備份保留最新 N 份（不會刪除永久升級備份）。
    - 若 db_path 尚不存在，回傳 None。
    """
    if not db_path.exists():
        return None
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = taiwan_now().strftime("%Y%m%d_%H%M%S")
    target = backup_dir / f"{prefix}_{stamp}.db"
    # 若同秒觸發多次備份，加上微秒避免覆蓋
    if target.exists():
        target = backup_dir / f"{prefix}_{stamp}_{taiwan_now().strftime('%f')}.db"
    shutil.copy2(db_path, target)

    if max_rolling > 0:
        existing = sorted(backup_dir.glob(f"{prefix}_*.db"))
        if len(existing) > max_rolling:
            for old_file in existing[:-max_rolling]:
                try:
                    old_file.unlink()
                except OSError:
                    pass
    return target


def save_conflict_report(conflicts: list[dict], backup_dir: Path = BACKUP_DIR) -> Path | None:
    """將時間相同但內容不同的衝突紀錄保存成 JSON 檔案，供人工檢視。"""
    if not conflicts:
        return None
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = taiwan_now().strftime("%Y%m%d_%H%M%S")
    path = backup_dir / f"sync_conflicts_{stamp}.json"
    payload = {
        "generated_at": taiwan_now_str(),
        "timezone": "Asia/Taipei (UTC+8)",
        "conflict_count": len(conflicts),
        "conflicts": conflicts,
    }
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


# ───────────── 核心雙向同步引擎（可注入 mock worksheet 供自動化測試） ─────────────
def open_google_worksheet(
    spreadsheet_id: str,
    key_path: Path = KEY_PATH,
    sheet_name: str = SHEET_NAME,
):
    """開啟 Google Sheets 指定工作表，並轉譯常見錯誤為中文提示。"""
    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError as exc:
        raise RuntimeError(
            "缺少雲端同步套件，請在終端機執行：\npip install gspread google-auth"
        ) from exc

    if not key_path.exists():
        double_ext = key_path.parent / "service_account.json.json"
        if double_ext.exists():
            raise FileNotFoundError(
                f"偵測到檔名多了副檔名：{double_ext.name}\n"
                "請將它重新命名為 service_account.json 後再試。"
            )
        raise FileNotFoundError(
            f"找不到金鑰檔案：\n{key_path}\n\n"
            "請確認 service_account.json 與本程式放在同一個資料夾。"
        )

    sheet_id = extract_spreadsheet_id(spreadsheet_id)
    if not sheet_id:
        raise ValueError("尚未設定 Google Sheets 試算表 ID。")

    try:
        creds = Credentials.from_service_account_file(str(key_path), scopes=SCOPES)
        client = gspread.authorize(creds)
        ss = client.open_by_key(sheet_id)
    except gspread.exceptions.SpreadsheetNotFound as exc:
        raise RuntimeError("找不到指定的 Google 試算表，請檢查試算表 ID 是否正確。") from exc
    except gspread.exceptions.APIError as exc:
        email = get_service_account_email(key_path)
        hint = f"\n服務帳號：{email}" if email else ""
        raise RuntimeError(
            f"無法存取 Google 試算表（權限不足或 API 未啟用）。\n"
            f"請確認試算表已共用給服務帳號並設為「編輯者」。{hint}"
        ) from exc
    except Exception as exc:
        raise RuntimeError(f"無法連線至 Google 雲端，請檢查網路狀態。\n詳細資訊：{exc}") from exc

    try:
        return ss.worksheet(sheet_name)
    except gspread.exceptions.WorksheetNotFound as exc:
        raise RuntimeError(
            f"試算表中找不到「{sheet_name}」分頁，請確認已完成 GAS 第一階段初始化。"
        ) from exc


def _row_to_cloud_dict(row: list[str], row_index: int) -> dict | None:
    """將 Google Sheets 一列資料轉為標準 dict。"""
    padded = list(row) + [""] * max(0, 8 - len(row))
    cid = str(padded[0]).strip()
    if not cid:
        return None
    work_date = str(padded[1]).strip()[:10]
    title = str(padded[2]).strip()
    content = str(padded[3]).strip()
    status = str(padded[4]).strip() or "待辦"
    note = str(padded[5]).strip()
    created_at = normalize_timestamp(padded[6])
    updated_at = normalize_timestamp(padded[7] or padded[6])
    return {
        "row_index": row_index,
        "id": cid,
        "work_date": work_date,
        "title": title,
        "content": content,
        "status": status,
        "note": note,
        "created_at": created_at,
        "updated_at": updated_at,
    }


def _local_to_comparable(rec: dict) -> dict:
    """將本機紀錄轉成與雲端同構的比對欄位。"""
    cloud_status, cloud_note = local_to_cloud_status_note(rec["status"])
    floor = str(rec["floor"]).strip()
    room = str(rec["room"]).strip()
    title = room if floor == "未分類" else f"{floor} {room}".strip()
    return {
        "work_date": roc_to_gregorian(rec["record_date"]),
        "title": title,
        "content": str(rec["note"] or "").strip(),
        "status": cloud_status,
        "note": cloud_note,
        "created_at": normalize_timestamp(rec["created_at"]),
        "updated_at": normalize_timestamp(rec["updated_at"]),
    }


def _contents_equal(local_comp: dict, cloud_rec: dict) -> bool:
    """比對兩端核心資料（日期、標題、內容、狀態）是否一致。"""
    return (
        local_comp["work_date"] == cloud_rec["work_date"]
        and re.sub(r"\s+", " ", local_comp["title"]) == re.sub(r"\s+", " ", cloud_rec["title"])
        and re.sub(r"\s+", " ", local_comp["content"]) == re.sub(r"\s+", " ", cloud_rec["content"])
        and local_comp["status"] == cloud_rec["status"]
    )


def compute_and_execute_two_way_sync(
    local_records: list[dict],
    worksheet,
    backup_dir: Path = BACKUP_DIR,
) -> dict:
    """
    執行雙向同步演算與雲端寫入，並回傳需套用到本機 SQLite 的變更清單與詳細統計。

    回傳 dict：
    - pushed_to_cloud: int（本機新增推送到雲端）
    - updated_cloud: int（本機較新，回寫更新雲端）
    - to_insert_local: list[dict]（雲端新增，需寫入本機 SQLite）
    - to_update_local: list[dict]（雲端較新，需更新本機 SQLite）
    - skipped_same: int（內容一致或重複指紋略過）
    - conflicts: list[dict]（時間相同但內容不同，不覆蓋，列入衝突清單）
    - conflict_file: str | None（衝突清單 JSON 路徑）
    - synced_at: str（台灣時間）
    """
    all_values = worksheet.get_all_values()
    cloud_by_id: dict[str, dict] = {}
    cloud_fingerprints: set[tuple[str, str, str]] = set()

    for idx, row in enumerate(all_values[1:], start=2):
        item = _row_to_cloud_dict(row, idx)
        if not item:
            continue
        cloud_by_id[item["id"]] = item
        cloud_fingerprints.add(make_fingerprint(item["work_date"], item["title"], item["content"]))

    local_by_id: dict[str, dict] = {}
    local_fingerprints: set[tuple[str, str, str]] = set()
    for rec in local_records:
        cid = str(rec["cloud_id"]).strip()
        local_by_id[cid] = rec
        comp = _local_to_comparable(rec)
        local_fingerprints.add(make_fingerprint(comp["work_date"], comp["title"], comp["content"]))

    rows_to_append: list[list[str]] = []
    cloud_updates: list[tuple[int, list[str]]] = []
    to_insert_local: list[dict] = []
    to_update_local: list[dict] = []
    conflicts: list[dict] = []
    skipped_same = 0

    # 1. 檢查所有本機紀錄（新增推雲端 / 雙邊比對）
    for cid, lrec in local_by_id.items():
        lcomp = _local_to_comparable(lrec)
        crec = cloud_by_id.get(cid)

        if crec is None:
            # 第二層防重複：若雲端已存在完全相同的指紋，略過避免重複
            fp = make_fingerprint(lcomp["work_date"], lcomp["title"], lcomp["content"])
            if fp in cloud_fingerprints:
                skipped_same += 1
                continue
            rows_to_append.append([
                cid,
                lcomp["work_date"],
                lcomp["title"],
                lcomp["content"],
                lcomp["status"],
                lcomp["note"],
                lcomp["created_at"],
                lcomp["updated_at"],
            ])
            cloud_fingerprints.add(fp)
            continue

        # 兩端皆存在相同 cloud_id
        if _contents_equal(lcomp, crec):
            skipped_same += 1
            continue

        # 內容不同 -> 比對 updated_at（台灣時間 ISO 字串可直接字典序比較）
        if crec["updated_at"] > lcomp["updated_at"]:
            # 雲端較新 -> 更新本機
            floor, room = parse_title_to_floor_room(crec["title"])
            to_update_local.append({
                "local_id": lrec["id"],
                "cloud_id": cid,
                "record_date": gregorian_to_roc(crec["work_date"]),
                "floor": floor,
                "room": room,
                "note": crec["content"] or crec["title"],
                "status": cloud_status_to_local(crec["status"], crec["note"]),
                "updated_at": crec["updated_at"],
            })
        elif lcomp["updated_at"] > crec["updated_at"]:
            # 本機較新 -> 回寫更新雲端該列
            cloud_updates.append((
                crec["row_index"],
                [
                    cid,
                    lcomp["work_date"],
                    lcomp["title"],
                    lcomp["content"],
                    lcomp["status"],
                    lcomp["note"],
                    crec["created_at"],
                    lcomp["updated_at"],
                ],
            ))
        else:
            # 時間完全相同但內容不同 -> 絕不直接覆蓋，列入衝突清單
            conflicts.append({
                "cloud_id": cid,
                "updated_at": lcomp["updated_at"],
                "reason": "修改時間相同但兩端內容不同，已保留雙方原值未覆蓋",
                "local": {
                    "record_date": lrec["record_date"],
                    "floor": lrec["floor"],
                    "room": lrec["room"],
                    "note": lrec["note"],
                    "status": lrec["status"],
                },
                "cloud": {
                    "work_date": crec["work_date"],
                    "title": crec["title"],
                    "content": crec["content"],
                    "status": crec["status"],
                    "note": crec["note"],
                },
            })

    # 2. 檢查僅存在雲端的紀錄（手機 GAS 新增的 T2026... 等）-> 拉回本機 SQLite
    for cid, crec in cloud_by_id.items():
        if cid in local_by_id:
            continue
        fp = make_fingerprint(crec["work_date"], crec["title"], crec["content"])
        if fp in local_fingerprints:
            skipped_same += 1
            continue
        floor, room = parse_title_to_floor_room(crec["title"])
        to_insert_local.append({
            "cloud_id": cid,
            "record_date": gregorian_to_roc(crec["work_date"]),
            "floor": floor,
            "room": room,
            "note": crec["content"] or crec["title"],
            "status": cloud_status_to_local(crec["status"], crec["note"]),
            "created_at": crec["created_at"],
            "updated_at": crec["updated_at"],
        })
        local_fingerprints.add(fp)

    # 3. 寫入雲端（批次新增 + 逐列更新，皆採 RAW 模式）
    if rows_to_append:
        worksheet.append_rows(rows_to_append, value_input_option="RAW")

    for row_idx, row_values in cloud_updates:
        worksheet.update(
            range_name=f"A{row_idx}:H{row_idx}",
            values=[row_values],
            value_input_option="RAW",
        )

    conflict_path = save_conflict_report(conflicts, backup_dir=backup_dir)

    return {
        "pushed_to_cloud": len(rows_to_append),
        "updated_cloud": len(cloud_updates),
        "to_insert_local": to_insert_local,
        "to_update_local": to_update_local,
        "skipped_same": skipped_same,
        "conflicts": conflicts,
        "conflict_file": str(conflict_path) if conflict_path else None,
        "synced_at": taiwan_now_str(),
    }