# -*- coding: utf-8 -*-
"""错题数据存储：SQLite 记录错题 + 复习进度，照片归档到本地文件夹。"""

import json
import shutil
import sqlite3
from datetime import date, datetime
from pathlib import Path

import paths
import schedule

DB_FILE = "错题本.db"
CONFIG_FILE = "设置.json"

DEFAULT_CONFIG = {
    "intervals": schedule.DEFAULT_INTERVALS,          # 复习间隔（天）
    "subjects": ["数学", "语文", "英语", "物理", "化学", "生物",
                 "政治", "历史", "地理", "科学", "其他"],
    "auto_generate": True,                            # 启动时自动生成当天文档
    "last_export_date": "",                           # 最近一次生成文档的日期
}


# ---------------------------------------------------------------- 配置
def load_config() -> dict:
    cfg = dict(DEFAULT_CONFIG)
    f = paths.data_dir() / CONFIG_FILE
    if f.exists():
        try:
            cfg.update(json.loads(f.read_text(encoding="utf-8")))
        except Exception:
            pass
    if "intervals" not in cfg or not cfg["intervals"]:
        cfg["intervals"] = schedule.DEFAULT_INTERVALS
    return cfg


def save_config(cfg: dict) -> None:
    f = paths.data_dir() / CONFIG_FILE
    f.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def output_dir(cfg: dict = None) -> Path:
    cfg = cfg or load_config()
    custom = (cfg.get("output_dir") or "").strip()
    if custom:
        d = Path(custom)
        try:
            d.mkdir(parents=True, exist_ok=True)
            return d
        except Exception:
            pass
    return paths.default_output_dir()


# ---------------------------------------------------------------- 数据库
def _conn():
    conn = sqlite3.connect(paths.data_dir() / DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    paths.data_dir().mkdir(parents=True, exist_ok=True)
    paths.photo_dir().mkdir(parents=True, exist_ok=True)
    with _conn() as conn:
        conn.execute(
            """CREATE TABLE IF NOT EXISTS questions(
                   id          INTEGER PRIMARY KEY AUTOINCREMENT,
                   created_date TEXT NOT NULL,     -- 录入日期 YYYY-MM-DD
                   created_at   TEXT NOT NULL,     -- 录入时间
                   subject      TEXT DEFAULT '',
                   tags         TEXT DEFAULT '',
                   note         TEXT DEFAULT '',
                   image        TEXT DEFAULT '',   -- 相对 错题数据 目录的图片路径
                   archived     INTEGER DEFAULT 0  -- 0=在册 1=已删除
               )"""
        )
        conn.execute(
            """CREATE TABLE IF NOT EXISTS reviews(
                   id          INTEGER PRIMARY KEY AUTOINCREMENT,
                   question_id INTEGER NOT NULL,
                   round       INTEGER NOT NULL,   -- 第几次复习，从 1 开始
                   plan_date   TEXT NOT NULL,
                   exported_on TEXT NOT NULL,     -- 哪一天的文档里复习过
                   exported_at TEXT NOT NULL,
                   UNIQUE(question_id, round)
               )"""
        )
        conn.execute("CREATE INDEX IF NOT EXISTS idx_q_date ON questions(created_date)")


# ---------------------------------------------------------------- 照片归档
def import_photo(src: str, day: str = None) -> str:
    """把手机拍的照片压缩、摆正方向后存进 图片/日期/ 目录，返回相对路径。"""
    from PIL import Image, ImageOps

    src_path = Path(src)
    today = day or date.today().isoformat()
    day_dir = paths.photo_dir() / today
    day_dir.mkdir(parents=True, exist_ok=True)

    stamp = datetime.now().strftime("%H%M%S")
    dest = day_dir / f"{stamp}_{abs(hash(src_path.name)) % 10000:04d}.jpg"
    n = 1
    while dest.exists():
        dest = day_dir / f"{stamp}_{abs(hash(src_path.name)) % 10000:04d}_{n}.jpg"
        n += 1

    try:
        with Image.open(src_path) as im:
            im = ImageOps.exif_transpose(im)          # 手机竖拍会被自动转正
            if im.mode in ("RGBA", "P", "LA"):
                im = im.convert("RGB")
            im.thumbnail((2200, 2200))                 # 控制体积，保证清晰可读
            im.save(dest, "JPEG", quality=88, optimize=True)
    except Exception:
        shutil.copy2(src_path, dest)                   # 读不了就原样拷贝

    try:
        return str(dest.relative_to(paths.data_dir())).replace("\\", "/")
    except ValueError:
        return str(dest)


def photo_abs(rel: str) -> Path:
    """把库里存的相对路径还原成绝对路径。"""
    if not rel:
        return Path("")
    p = Path(rel)
    return p if p.is_absolute() else paths.data_dir() / p


# ---------------------------------------------------------------- 错题读写
def add_question(images, subject="", tags="", note="", created_date=None) -> int:
    """录入一道错题（可一次传多张照片，每张算一道题）。created_date 可指定补录日期。"""
    created_at = datetime.now()
    day = created_date or created_at.date().isoformat()
    count = 0
    with _conn() as conn:
        for img in images:
            rel = import_photo(img, day)
            conn.execute(
                "INSERT INTO questions(created_date,created_at,subject,tags,note,image) "
                "VALUES(?,?,?,?,?,?)",
                (day, created_at.strftime("%H:%M"), subject, tags, note, rel),
            )
            count += 1
    return count


def list_questions(today_iso=None, include_deleted=False):
    cond = "" if include_deleted else " AND archived=0"
    with _conn() as conn:
        rows = conn.execute(
            f"SELECT * FROM questions WHERE 1=1{cond} ORDER BY created_date DESC, id DESC"
        ).fetchall()
        return [dict(r) for r in rows]


def created_on(day_iso: str):
    with _conn() as conn:
        rows = conn.execute(
            "SELECT * FROM questions WHERE archived=0 AND created_date=? ORDER BY subject, id",
            (day_iso,),
        ).fetchall()
        return [dict(r) for r in rows]


def delete_question(qid: int) -> None:
    with _conn() as conn:
        conn.execute("UPDATE questions SET archived=1 WHERE id=?", (qid,))


def done_rounds(question_id: int) -> set:
    with _conn() as conn:
        rows = conn.execute(
            "SELECT round FROM reviews WHERE question_id=?", (question_id,)
        ).fetchall()
        return {int(r["round"]) for r in rows}


# ---------------------------------------------------------------- 复习计划
def due_items(today: date, cfg=None):
    """今日需要复习的错题（已到期的轮次全部列出，并标出逾期天数）。"""
    cfg = cfg or load_config()
    intervals = cfg.get("intervals") or schedule.DEFAULT_INTERVALS
    today_iso = today.isoformat()
    items = []
    with _conn() as conn:
        rows = conn.execute(
            "SELECT * FROM questions WHERE archived=0 AND created_date<=? "
            "ORDER BY created_date, subject, id",
            (today_iso,),
        ).fetchall()
        reviews = conn.execute("SELECT question_id, round FROM reviews").fetchall()
    done_map = {}
    for r in reviews:
        done_map.setdefault(int(r["question_id"]), set()).add(int(r["round"]))

    for row in rows:
        q = dict(row)
        start = datetime.strptime(q["created_date"], "%Y-%m-%d").date()
        done = done_map.get(q["id"], set())
        # 同一道题一天只推一次：只取最早的未完成轮次（漏做多天也不会堆在一起）
        for idx, plan in schedule.plan_dates(start, intervals):
            if idx in done:
                continue
            if plan > today:
                break
            items.append({
                "question": q,
                "round": idx,
                "plan_date": plan.isoformat(),
                "late_days": (today - plan).days,
            })
            break
    items.sort(key=lambda x: (x["question"]["created_date"], x["round"]))
    return items


def mark_exported(items, exported_on: str) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _conn() as conn:
        for it in items:
            conn.execute(
                "INSERT OR IGNORE INTO reviews(question_id,round,plan_date,exported_on,exported_at) "
                "VALUES(?,?,?,?,?)",
                (it["question"]["id"], it["round"], it["plan_date"], exported_on, now),
            )


def summary(today: date, cfg=None) -> dict:
    """今日概览：新增数量、各轮次待复习数量、科目分布。"""
    cfg = cfg or load_config()
    today_iso = today.isoformat()
    new_qs = created_on(today_iso)
    dues = due_items(today, cfg)
    rounds = {}
    for it in dues:
        rounds[it["round"]] = rounds.get(it["round"], 0) + 1
    subjects = {}
    for q in new_qs:
        s = q["subject"] or "未分类"
        subjects[s] = subjects.get(s, 0) + 1
    return {
        "new_count": len(new_qs),
        "new_subjects": subjects,
        "due_count": len(dues),
        "due_rounds": rounds,
        "new_questions": new_qs,
        "due_items": dues,
    }


def force_mark_round(question_id: int, round_index: int, exported_on: str) -> None:
    """补登记某次复习已完成（用于补录/修正历史记录）。"""
    with _conn() as conn:
        row = conn.execute("SELECT created_date FROM questions WHERE id=?", (question_id,)).fetchone()
        start = datetime.strptime(row["created_date"], "%Y-%m-%d").date()
        plan = schedule.plan_dates(start, load_config()["intervals"])[round_index - 1][1]
        conn.execute(
            "INSERT OR IGNORE INTO reviews(question_id,round,plan_date,exported_on,exported_at) "
            "VALUES(?,?,?,?,?)",
            (question_id, round_index, plan.isoformat(), exported_on,
             datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        )
