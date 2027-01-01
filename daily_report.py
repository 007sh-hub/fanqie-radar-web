#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
旧句子·番茄扫版工作台 —— 本地化增量对比与 Excel 日报脚本
Version: v1.1.0

功能：
1. 兼容 WindXRan/fanqie-radar 的多文件日期快照（fanqie_{gender}_{rank}_ranks_{YYYYMMDD}.json）
   以及单文件快照（./data/today.json / ./data/yesterday.json，支持 categories[] 或 books[] 或顶层数组）。
2. 按「书名 + 作者」归一化匹配最新两日数据，计算【排名变化】和【在读日增量】。
3. 黑马判定：默认【字数 <= 30万】且【单日在读增量 >= 2万 或 排名跃升 >= 10位】。
4. 输出包含 3 个 Sheet 的 Excel（.xlsx）：
   - 今日黑马飙升榜（黑马标红高亮）
   - 全量榜单明细（黑马标红高亮）
   - 高频热词统计
5. 内置零依赖纯标准库 OOXML (.xlsx) 写入器；若环境已安装 openpyxl 则自动优先使用。
6. 支持 --export-web-json 把多份 fanqie-radar 快照合并为工作台所需的 ./data/today.json
   与 ./data/yesterday.json（仅在日期推进或指定 --force-rotate 时轮换，防止重复跑覆盖昨日数据）。

兼容 Python 3.9+，零强制第三方依赖。
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

VERSION = "v1.1.0"

# 常见爽点/题材热词词典（用于书名与标签的高频热词提取）
HOT_KEYWORDS = [
    "重生", "穿越", "穿书", "年代", "八零", "七零", "九零", "六零", "末世", "系统",
    "空间", "签到", "直播", "神豪", "奶爸", "萌宝", "团宠", "真假千金", "替身", "白月光",
    "追妻", "火葬场", "退婚", "离婚", "闪婚", "先婚后爱", "豪门", "总裁", "大佬", "战神",
    "赘婿", "反派", "女主", "男主", "病娇", "发疯", "读心", "听劝", "玄学", "算命",
    "种田", "经商", "美食", "医妃", "毒妃", "王妃", "权谋", "科举", "宫斗", "宅斗",
    "修仙", "仙侠", "诡异", "规则怪谈", "无限流", "惊悚", "悬疑", "刑侦", "法医", "脑洞",
    "御兽", "网游", "电竞", "高武", "灵气复苏", "都市", "兵王", "神医", "鉴宝", "古玩",
    "娱乐圈", "学霸", "校园", "甜宠", "虐恋", "复仇", "逆袭", "打脸", "清醒", "恶女",
    "娇软", "双洁", "马甲", "摆烂", "躺平", "咸鱼", "无敌", "爽文", "快穿", "军婚",
    "随军", "囤货", "基建", "求生", "公路", "海岛", "星际", "兽世", "虫族", "废土",
]

STOP_TOKENS = {
    "的", "了", "我", "你", "他", "她", "在", "是", "和", "与", "被", "把", "后", "前",
    "到", "给", "从", "对", "将", "却", "也", "都", "就", "还", "又", "再", "很", "超",
    "大", "小", "新", "老", "这", "那", "个", "人", "说", "看", "来", "去", "让", "连载",
    "连载中", "完结", "已完结", "番茄", "小说", "阅读", "榜单",
}

CHANNEL_MAP = {
    "male": "男频",
    "female": "女频",
    "short": "短篇",
    "男频": "男频",
    "女频": "女频",
    "短篇": "短篇",
}

RANK_TYPE_MAP = {
    "read": "阅读榜",
    "new": "新书榜",
    "surge": "飙升榜",
    "peak": "巅峰榜",
    "completed": "完结榜",
    "阅读榜": "阅读榜",
    "新书榜": "新书榜",
    "飙升榜": "飙升榜",
    "巅峰榜": "巅峰榜",
    "完结榜": "完结榜",
}

SNAPSHOT_RE = re.compile(
    r"fanqie_(?P<gender>[a-z]+)_(?P<rank>[a-z]+)_ranks_(?P<date>\d{8})\.json$",
    re.IGNORECASE,
)


def norm_text(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", "", str(val)).strip()


def norm_date(val: Any) -> str:
    if not val:
        return ""
    s = str(val).strip()
    m = re.search(r"(\d{4})[-/_]?(\d{2})[-/_]?(\d{2})", s)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return s


def parse_cn_number(val: Any) -> Optional[int]:
    """解析 '24.1万' / '1.2亿' / '12,345' / 241000 为整数。"""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return int(round(val))
    s = str(val).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s or s in {"-", "--", "暂无", "未知"}:
        return None
    m = re.match(r"^([+-]?\d+(?:\.\d+)?)(亿|万|千|w|W|k|K)?", s)
    if not m:
        return None
    num = float(m.group(1))
    unit = m.group(2) or ""
    if unit == "亿":
        num *= 100_000_000
    elif unit in {"万", "w", "W"}:
        num *= 10_000
    elif unit in {"千", "k", "K"}:
        num *= 1_000
    return int(round(num))


def parse_float(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    m = re.search(r"(\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def parse_word_count_wan(raw_book: Dict[str, Any]) -> Optional[float]:
    """统一提取字数为「万字」浮点数；缺失时返回 None（不静默编造）。"""
    for key in ("word_count_wan", "words_wan"):
        if raw_book.get(key) is not None:
            v = parse_float(raw_book.get(key))
            if v is not None:
                return round(v, 2)
    for key in ("word_count", "words", "字数"):
        raw = raw_book.get(key)
        if raw is None or str(raw).strip() == "":
            continue
        s = str(raw).strip()
        if "万" in s or "亿" in s or "千" in s or "w" in s.lower() or "k" in s.lower():
            n = parse_cn_number(s)
            if n is not None:
                return round(n / 10_000.0, 2)
        else:
            n = parse_cn_number(s)
            if n is not None:
                # 兼容有人直接填“18.5”表示万字，或填“185000”表示字数
                if n >= 1000:
                    return round(n / 10_000.0, 2)
                return round(float(n), 2)
    return None


def extract_book_id(raw_book: Dict[str, Any]) -> str:
    bid = raw_book.get("book_id") or raw_book.get("id") or ""
    if bid:
        return str(bid).strip()
    url = str(raw_book.get("url") or raw_book.get("link") or "")
    m = re.search(r"/page/(\d+)", url)
    return m.group(1) if m else ""


def normalize_tags(raw_tags: Any) -> List[str]:
    if raw_tags is None:
        return []
    if isinstance(raw_tags, list):
        return [str(t).strip() for t in raw_tags if str(t).strip()]
    if isinstance(raw_tags, str):
        parts = re.split(r"[,，/|、;；\s]+", raw_tags)
        return [p.strip() for p in parts if p.strip()]
    return []


def map_channel(raw_val: Any) -> str:
    if not raw_val:
        return "未知"
    s = str(raw_val).strip()
    return CHANNEL_MAP.get(s.lower(), CHANNEL_MAP.get(s, s))


def map_rank_type(raw_val: Any) -> str:
    if not raw_val:
        return "阅读榜"
    s = str(raw_val).strip()
    return RANK_TYPE_MAP.get(s.lower(), RANK_TYPE_MAP.get(s, s))


def normalize_book_record(
    raw: Dict[str, Any],
    default_channel: str = "",
    default_rank_type: str = "",
    default_category: str = "",
    default_date: str = "",
    fallback_rank: Optional[int] = None,
) -> Dict[str, Any]:
    title = str(raw.get("title") or raw.get("book_name") or raw.get("书名") or "").strip()
    author = str(raw.get("author") or raw.get("作者") or "").strip()
    channel = map_channel(raw.get("channel") or raw.get("gender") or raw.get("频道") or default_channel)
    rank_type = map_rank_type(raw.get("rank_type") or raw.get("board") or raw.get("榜单类型") or default_rank_type)
    category = str(raw.get("category") or raw.get("category_name") or raw.get("分类") or default_category or "综合").strip()

    raw_rank = raw.get("rank") if raw.get("rank") is not None else raw.get("当前排名")
    rank_int = parse_cn_number(raw_rank) if raw_rank is not None else fallback_rank

    reads_int = parse_cn_number(
        raw.get("read_count")
        if raw.get("read_count") is not None
        else raw.get("reads") or raw.get("当前在读") or raw.get("reading_count")
    )
    favorites_int = parse_cn_number(
        raw.get("favorites")
        if raw.get("favorites") is not None
        else raw.get("collect_count") or raw.get("collection") or raw.get("收藏数")
    )
    score = parse_float(raw.get("score") if raw.get("score") is not None else raw.get("rating") or raw.get("评分"))
    word_count_wan = parse_word_count_wan(raw)
    chapters = parse_cn_number(raw.get("chapters") if raw.get("chapters") is not None else raw.get("章节数"))

    published_at = str(
        raw.get("published_at") or raw.get("publish_date") or raw.get("shelf_time") or raw.get("上架时间") or ""
    ).strip()
    tags = normalize_tags(raw.get("tags") if raw.get("tags") is not None else raw.get("标签"))
    intro = str(raw.get("intro") or raw.get("abstract") or raw.get("summary") or raw.get("简介") or "").strip()
    book_id = extract_book_id(raw)
    url = str(raw.get("url") or raw.get("link") or raw.get("作品直达链接") or "").strip()
    if not url and book_id:
        url = f"https://fanqienovel.com/page/{book_id}"

    # 短篇自动识别兜底
    if channel == "未知" and any(k in category for k in ("短篇", "盐言", "故事")):
        channel = "短篇"

    return {
        "book_id": book_id,
        "rank_type": rank_type,
        "channel": channel,
        "category": category,
        "rank": rank_int,
        "title": title,
        "author": author,
        "score": round(score, 1) if score is not None else None,
        "favorites": favorites_int,
        "word_count_wan": word_count_wan,
        "chapters": chapters,
        "read_count": reads_int,
        "reads_text": f"{reads_int / 10000:.1f}万" if reads_int is not None and reads_int >= 10000 else (str(reads_int) if reads_int is not None else ""),
        "status": str(raw.get("status") or "").strip(),
        "published_at": published_at,
        "tags": tags,
        "intro": intro,
        "url": url,
        "snapshot_date": norm_date(raw.get("snapshot_date") or default_date),
    }


def load_snapshot_file(path: Path) -> Tuple[str, List[Dict[str, Any]]]:
    """读取单个 JSON 快照文件（兼容 categories[]、books[]、顶层 list 三种格式）。"""
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    m = SNAPSHOT_RE.search(path.name)
    file_channel = m.group("gender") if m else ""
    file_rank = m.group("rank") if m else ""
    file_date = norm_date(m.group("date")) if m else ""

    books: List[Dict[str, Any]] = []
    if isinstance(data, list):
        snap_date = file_date
        for idx, item in enumerate(data, start=1):
            if isinstance(item, dict):
                books.append(normalize_book_record(item, file_channel, file_rank, "", snap_date, idx))
    elif isinstance(data, dict):
        snap_date = norm_date(data.get("date") or data.get("snapshot_date") or data.get("updated_at") or file_date)
        default_ch = data.get("channel") or data.get("gender") or file_channel
        default_rk = data.get("rank_type") or data.get("rank") or file_rank
        if isinstance(data.get("categories"), list):
            for cat in data["categories"]:
                if not isinstance(cat, dict):
                    continue
                cat_name = str(cat.get("category_name") or cat.get("name") or cat.get("category") or "综合")
                cat_books = cat.get("books") or []
                for idx, item in enumerate(cat_books, start=1):
                    if isinstance(item, dict):
                        books.append(normalize_book_record(item, default_ch, default_rk, cat_name, snap_date, idx))
        elif isinstance(data.get("books"), list):
            for idx, item in enumerate(data["books"], start=1):
                if isinstance(item, dict):
                    books.append(normalize_book_record(item, default_ch, default_rk, "", snap_date, idx))
        elif isinstance(data.get("data"), list):
            for idx, item in enumerate(data["data"], start=1):
                if isinstance(item, dict):
                    books.append(normalize_book_record(item, default_ch, default_rk, "", snap_date, idx))
        else:
            raise ValueError(f"无法识别的 JSON 快照结构: {path}")
    else:
        raise ValueError(f"快照根节点不是 dict 或 list: {path}")

    books = [b for b in books if b["title"]]
    if not snap_date:
        snap_date = next((b["snapshot_date"] for b in books if b["snapshot_date"]), "")
    if not snap_date:
        snap_date = dt.datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d")
    return snap_date, books


def discover_snapshots(data_dir: Path) -> Tuple[Tuple[str, List[Dict[str, Any]]], Optional[Tuple[str, List[Dict[str, Any]]]]]:
    """
    自动在 data_dir 中寻找最新两天的数据：
    1) 优先按 fanqie_{gender}_{rank}_ranks_{YYYYMMDD}.json 分组并合并同日全部频道/榜单。
    2) 其次回退到 today.json / yesterday.json。
    3) 最后按任意 *.json 文件修改时间取最新两份。
    """
    if not data_dir.exists():
        raise FileNotFoundError(f"数据目录不存在: {data_dir}")

    grouped: Dict[str, List[Path]] = {}
    for p in sorted(data_dir.glob("*.json")):
        m = SNAPSHOT_RE.search(p.name)
        if m:
            d = norm_date(m.group("date"))
            grouped.setdefault(d, []).append(p)

    if grouped:
        dates = sorted(grouped.keys())
        latest_date = dates[-1]
        today_books: List[Dict[str, Any]] = []
        for p in grouped[latest_date]:
            _, bs = load_snapshot_file(p)
            today_books.extend(bs)
        today_books = deduplicate_books(today_books)
        yesterday_pair = None
        if len(dates) >= 2:
            prev_date = dates[-2]
            prev_books: List[Dict[str, Any]] = []
            for p in grouped[prev_date]:
                _, bs = load_snapshot_file(p)
                prev_books.extend(bs)
            yesterday_pair = (prev_date, deduplicate_books(prev_books))
        return (latest_date, today_books), yesterday_pair

    today_file = data_dir / "today.json"
    yest_file = data_dir / "yesterday.json"
    if today_file.exists():
        today_pair = load_snapshot_file(today_file)
        today_pair = (today_pair[0], deduplicate_books(today_pair[1]))
        yest_pair = None
        if yest_file.exists():
            yp = load_snapshot_file(yest_file)
            yest_pair = (yp[0], deduplicate_books(yp[1]))
        return today_pair, yest_pair

    others = [
        p for p in data_dir.glob("*.json")
        if p.name.lower() not in {"config.json", "ads.json", "package.json", "manifest.json"}
    ]
    if not others:
        raise FileNotFoundError(f"在 {data_dir} 中未找到任何 JSON 快照文件。")
    others.sort(key=lambda p: p.stat().st_mtime)
    today_pair = load_snapshot_file(others[-1])
    today_pair = (today_pair[0], deduplicate_books(today_pair[1]))
    yest_pair = None
    if len(others) >= 2:
        yp = load_snapshot_file(others[-2])
        yest_pair = (yp[0], deduplicate_books(yp[1]))
    return today_pair, yest_pair


def deduplicate_books(books: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """按 (书名+作者, 榜单类型, 分类) 去重，保留在读更高或排名更靠前的记录。"""
    best: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    for b in books:
        key = (f"{norm_text(b['title'])}|{norm_text(b['author'])}", b["rank_type"], b["category"])
        prev = best.get(key)
        if prev is None:
            best[key] = b
            continue
        cur_reads = b.get("read_count") if b.get("read_count") is not None else -1
        prev_reads = prev.get("read_count") if prev.get("read_count") is not None else -1
        cur_rank = b.get("rank") if b.get("rank") is not None else 999999
        prev_rank = prev.get("rank") if prev.get("rank") is not None else 999999
        if (cur_reads > prev_reads) or (cur_reads == prev_reads and cur_rank < prev_rank):
            best[key] = b
    return list(best.values())


def compare_snapshots(
    today_books: List[Dict[str, Any]],
    yesterday_books: Optional[List[Dict[str, Any]]],
    max_words: float = 30.0,
    min_read_delta: int = 20000,
    min_rank_jump: int = 10,
    allow_unknown_words: bool = False,
) -> List[Dict[str, Any]]:
    """
    核心算法：按「书名+作者」匹配昨日快照，计算排名变化与在读日增量，并标记黑马潜力书。
    """
    prev_by_key_board: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    prev_by_key: Dict[str, Dict[str, Any]] = {}
    if yesterday_books:
        for b in yesterday_books:
            bk = f"{norm_text(b['title'])}|{norm_text(b['author'])}"
            kb = (bk, b["rank_type"], b["category"])
            prev_by_key_board[kb] = b
            old = prev_by_key.get(bk)
            if old is None or (b.get("read_count") or -1) > (old.get("read_count") or -1):
                prev_by_key[bk] = b

    results: List[Dict[str, Any]] = []
    for b in today_books:
        item = dict(b)
        bk = f"{norm_text(b['title'])}|{norm_text(b['author'])}"
        prev = prev_by_key_board.get((bk, b["rank_type"], b["category"])) or prev_by_key.get(bk)

        rank_delta: Optional[int] = None
        read_delta: Optional[int] = None
        match_status = "新上榜" if yesterday_books else "无昨日快照"

        if prev is not None:
            match_status = "昨日在榜"
            if item.get("rank") is not None and prev.get("rank") is not None:
                # 正数代表排名上升（例如从第 25 名升到第 8 名，变化 = +17）
                rank_delta = prev["rank"] - item["rank"]
            if item.get("read_count") is not None and prev.get("read_count") is not None:
                read_delta = item["read_count"] - prev["read_count"]

        item["prev_rank"] = prev.get("rank") if prev else None
        item["prev_read_count"] = prev.get("read_count") if prev else None
        item["rank_delta"] = rank_delta
        item["read_delta"] = read_delta
        item["match_status"] = match_status

        wc = item.get("word_count_wan")
        words_ok = (wc is not None and wc <= max_words) or (wc is None and allow_unknown_words)
        read_hit = read_delta is not None and read_delta >= min_read_delta
        rank_hit = rank_delta is not None and rank_delta >= min_rank_jump

        reasons: List[str] = []
        if words_ok and (read_hit or rank_hit):
            is_dh = True
            if wc is None:
                reasons.append("字数未提供(已放宽)")
            else:
                reasons.append(f"字数{wc:g}万≤{max_words:g}万")
            if read_hit:
                reasons.append(f"日增+{read_delta / 10000:.2f}万")
            if rank_hit:
                reasons.append(f"排名跃升+{rank_delta}位")
        else:
            is_dh = False

        item["is_dark_horse"] = is_dh
        item["dark_horse_reason"] = " | ".join(reasons)
        results.append(item)

    # 排序：黑马优先 -> 在读日增量降序 -> 排名跃升降序 -> 当前在读降序
    results.sort(
        key=lambda x: (
            0 if x["is_dark_horse"] else 1,
            -(x["read_delta"] if x["read_delta"] is not None else -10**12),
            -(x["rank_delta"] if x["rank_delta"] is not None else -10**9),
            -(x["read_count"] if x["read_count"] is not None else -1),
        )
    )
    return results


def extract_hot_keywords(books: List[Dict[str, Any]], top_n: int = 30) -> List[Dict[str, Any]]:
    counts: Counter[str] = Counter()
    channels_map: Dict[str, Counter[str]] = {}
    dark_counts: Counter[str] = Counter()

    for b in books:
        title = b.get("title") or ""
        tags = b.get("tags") or []
        ch = b.get("channel") or "未知"
        hit_words = set()

        for kw in HOT_KEYWORDS:
            if kw in title:
                hit_words.add(kw)
        for t in tags:
            t_clean = t.strip()
            if len(t_clean) >= 2 and t_clean not in STOP_TOKENS:
                hit_words.add(t_clean)

        for w in hit_words:
            counts[w] += 1
            channels_map.setdefault(w, Counter())[ch] += 1
            if b.get("is_dark_horse"):
                dark_counts[w] += 1

    out: List[Dict[str, Any]] = []
    for word, cnt in counts.most_common(top_n):
        ch_stat = " / ".join(f"{k}:{v}" for k, v in channels_map[word].most_common())
        out.append({
            "keyword": word,
            "count": cnt,
            "dark_horse_count": dark_counts[word],
            "channel_breakdown": ch_stat,
        })
    return out


# ---------------- Excel 导出（优先 openpyxl，无则使用纯标准库 OOXML） ----------------

HEADERS_DETAIL = [
    "榜单类型", "频道", "分类", "当前排名", "排名变化", "书名", "作者", "评分",
    "收藏数", "字数(万)", "当前在读", "在读日增量", "上架时间", "标签", "简介",
    "作品直达链接", "匹配状态", "是否黑马", "命中原因",
]


def book_to_row(b: Dict[str, Any]) -> List[Any]:
    return [
        b.get("rank_type", ""),
        b.get("channel", ""),
        b.get("category", ""),
        b.get("rank") if b.get("rank") is not None else "",
        b.get("rank_delta") if b.get("rank_delta") is not None else "",
        b.get("title", ""),
        b.get("author", ""),
        b.get("score") if b.get("score") is not None else "",
        b.get("favorites") if b.get("favorites") is not None else "",
        b.get("word_count_wan") if b.get("word_count_wan") is not None else "",
        b.get("read_count") if b.get("read_count") is not None else "",
        b.get("read_delta") if b.get("read_delta") is not None else "",
        b.get("published_at", ""),
        " / ".join(b.get("tags") or []),
        b.get("intro", ""),
        b.get("url", ""),
        b.get("match_status", ""),
        "黑马潜力书" if b.get("is_dark_horse") else "",
        b.get("dark_horse_reason", ""),
    ]


def _col_letter(idx: int) -> str:
    """1-indexed column number to Excel column letter."""
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def _xml_cell(ref: str, value: Any, style_id: int = 0) -> str:
    if value is None or value == "":
        return f'<c r="{ref}" s="{style_id}"/>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}" s="{style_id}"><v>{value}</v></c>'
    text = xml_escape(str(value))
    # 去除 Excel XML 不允许的控制字符
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)
    return f'<c r="{ref}" t="inlineStr" s="{style_id}"><is><t xml:space="preserve">{text}</t></is></c>'


def _build_sheet_xml(rows: List[List[Any]], widths: List[int], highlight_rows: Optional[set] = None) -> str:
    highlight_rows = highlight_rows or set()
    cols_xml = "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(widths, start=1)
    )
    row_xmls: List[str] = []
    for r_idx, row in enumerate(rows, start=1):
        if r_idx == 1:
            style = 1  # 表头
        elif r_idx in highlight_rows:
            style = 2  # 黑马标红高亮
        else:
            style = 0  # 普通单元格
        cells = "".join(
            _xml_cell(f"{_col_letter(c_idx)}{r_idx}", val, style)
            for c_idx, val in enumerate(row, start=1)
        )
        ht = ' ht="24" customHeight="1"' if r_idx == 1 else ""
        row_xmls.append(f'<row r="{r_idx}"{ht}>{cells}</row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '</sheetView></sheetViews>'
        f'<cols>{cols_xml}</cols>'
        f'<sheetData>{"".join(row_xmls)}</sheetData>'
        '</worksheet>'
    )


def write_xlsx_stdlib(out_path: Path, sheets: List[Tuple[str, List[List[Any]], List[int], set]]) -> None:
    """纯标准库生成合法 OOXML .xlsx 文件，支持冻结首行、列宽、表头与黑马红底高亮。"""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="3">'
        '<font><sz val="10"/><name val="Microsoft YaHei"/></font>'
        '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Microsoft YaHei"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF991B1B"/><name val="Microsoft YaHei"/></font>'
        '</fonts>'
        '<fills count="4">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1F2937"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>'
        '</fills>'
        '<borders count="2">'
        '<border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border>'
        '<left style="thin"><color rgb="FFE5E7EB"/></left>'
        '<right style="thin"><color rgb="FFE5E7EB"/></right>'
        '<top style="thin"><color rgb="FFE5E7EB"/></top>'
        '<bottom style="thin"><color rgb="FFE5E7EB"/></bottom>'
        '<diagonal/>'
        '</border>'
        '</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="0"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
        '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="0"/></xf>'
        '</cellXfs>'
        '</styleSheet>'
    )

    content_types_overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, len(sheets) + 1)
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        f'{content_types_overrides}'
        '</Types>'
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        '</Relationships>'
    )

    sheet_entries = "".join(
        f'<sheet name="{xml_escape(name)}" sheetId="{i}" r:id="rId{i}"/>'
        for i, (name, _, _, _) in enumerate(sheets, start=1)
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{sheet_entries}</sheets>'
        '</workbook>'
    )

    wb_rels = "".join(
        f'<Relationship Id="rId{i}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        f'Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(sheets) + 1)
    )
    styles_rid = len(sheets) + 1
    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'{wb_rels}'
        f'<Relationship Id="rId{styles_rid}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        for i, (_, rows, widths, highlights) in enumerate(sheets, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", _build_sheet_xml(rows, widths, highlights))


def write_xlsx_openpyxl(out_path: Path, sheets: List[Tuple[str, List[List[Any]], List[int], set]]) -> None:
    import openpyxl  # type: ignore
    from openpyxl.styles import Alignment, Font, PatternFill  # type: ignore

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(bold=True, color="FFFFFF", name="Microsoft YaHei", size=10)
    dh_fill = PatternFill("solid", fgColor="FEE2E2")
    dh_font = Font(bold=True, color="991B1B", name="Microsoft YaHei", size=10)
    normal_font = Font(name="Microsoft YaHei", size=10)

    for name, rows, widths, highlights in sheets:
        ws = wb.create_sheet(title=name)
        ws.freeze_panes = "A2"
        for r_idx, row in enumerate(rows, start=1):
            ws.append(row)
            for c_idx in range(1, len(row) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if r_idx == 1:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif r_idx in highlights:
                    cell.fill = dh_fill
                    cell.font = dh_font
                    cell.alignment = Alignment(vertical="center")
                else:
                    cell.font = normal_font
                    cell.alignment = Alignment(vertical="center")
        for c_idx, width in enumerate(widths, start=1):
            ws.column_dimensions[_col_letter(c_idx)].width = width
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def export_excel_report(books: List[Dict[str, Any]], hotwords: List[Dict[str, Any]], out_path: Path) -> str:
    dark_books = [b for b in books if b.get("is_dark_horse")]
    widths_detail = [10, 8, 12, 9, 9, 28, 14, 7, 10, 10, 12, 12, 12, 24, 42, 36, 10, 12, 28]

    sheet1_rows = [HEADERS_DETAIL] + [book_to_row(b) for b in dark_books]
    sheet1_hl = set(range(2, len(sheet1_rows) + 1))

    sheet2_rows = [HEADERS_DETAIL] + [book_to_row(b) for b in books]
    sheet2_hl = {idx for idx, b in enumerate(books, start=2) if b.get("is_dark_horse")}

    sheet3_rows = [["排名", "高频爽点词", "出现书目数", "黑马命中数", "频道分布"]]
    for idx, hw in enumerate(hotwords, start=1):
        sheet3_rows.append([idx, hw["keyword"], hw["count"], hw["dark_horse_count"], hw["channel_breakdown"]])
    widths_hw = [8, 18, 12, 12, 36]

    sheets = [
        ("今日黑马飙升榜", sheet1_rows, widths_detail, sheet1_hl),
        ("全量榜单明细", sheet2_rows, widths_detail, sheet2_hl),
        ("高频热词统计", sheet3_rows, widths_hw, set()),
    ]

    try:
        import openpyxl  # noqa: F401
        write_xlsx_openpyxl(out_path, sheets)
        return "openpyxl"
    except ImportError:
        write_xlsx_stdlib(out_path, sheets)
        return "stdlib-ooxml"


def export_web_snapshots(
    out_dir: Path,
    today_date: str,
    today_books: List[Dict[str, Any]],
    yesterday_pair: Optional[Tuple[str, List[Dict[str, Any]]]],
    force_rotate: bool = False,
) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    today_path = out_dir / "today.json"
    yest_path = out_dir / "yesterday.json"

    # 若显式拿到了昨日多文件快照，直接写入 yesterday.json
    if yesterday_pair is not None:
        y_date, y_books = yesterday_pair
        yest_payload = {
            "version": VERSION,
            "date": y_date,
            "updated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "books": y_books,
        }
        yest_path.write_text(json.dumps(yest_payload, ensure_ascii=False, indent=2), encoding="utf-8")
    elif today_path.exists():
        # 仅当新快照日期晚于现有 today.json，或强制轮换时才覆盖 yesterday.json
        try:
            old_data = json.loads(today_path.read_text(encoding="utf-8"))
            old_date = norm_date(old_data.get("date"))
        except Exception:
            old_date = ""
        if force_rotate or (today_date and old_date and today_date > old_date):
            yest_path.write_text(today_path.read_text(encoding="utf-8"), encoding="utf-8")

    today_payload = {
        "version": VERSION,
        "date": today_date,
        "updated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "count": len(today_books),
        "books": today_books,
    }
    today_path.write_text(json.dumps(today_payload, ensure_ascii=False, indent=2), encoding="utf-8")


def generate_demo_snapshots(demo_dir: Path) -> Tuple[Path, Path]:
    """生成用于自检的 2 日演示快照（遵循 fanqie-radar 多文件结构），便于离线验证全流程。"""
    demo_dir.mkdir(parents=True, exist_ok=True)
    today = dt.date.today()
    yest = today - dt.timedelta(days=1)
    y_tag = yest.strftime("%Y%m%d")
    t_tag = today.strftime("%Y%m%d")

    sample_yest = {
        "date": yest.strftime("%Y-%m-%d"),
        "channel": "female",
        "rank_type": "new",
        "categories": [{
            "category_name": "年代重生",
            "books": [
                {
                    "book_id": "7400000000000000001",
                    "title": "八零随军：退婚后我靠空间囤货暴富",
                    "author": "林晚枝",
                    "rank": 18,
                    "read_count": 48000,
                    "score": 9.3,
                    "favorites": 12400,
                    "word_count": 185000,
                    "published_at": "2026-12-12",
                    "tags": ["重生", "年代", "空间", "囤货", "军婚"],
                    "intro": "前世被渣男一家吸血致死，重生八零她当众退婚搬空库房，转身随军发家致富。",
                },
                {
                    "book_id": "7400000000000000002",
                    "title": "长篇老书稳定在榜",
                    "author": "测试作者乙",
                    "rank": 5,
                    "read_count": 320000,
                    "score": 8.9,
                    "favorites": 56000,
                    "word_count": 680000,
                    "published_at": "2025-11-01",
                    "tags": ["豪门", "甜宠"],
                    "intro": "用于验证超过30万字不会被误判为黑马。",
                },
            ],
        }],
    }
    sample_today = {
        "date": today.strftime("%Y-%m-%d"),
        "channel": "female",
        "rank_type": "new",
        "categories": [{
            "category_name": "年代重生",
            "books": [
                {
                    "book_id": "7400000000000000001",
                    "title": "八零随军：退婚后我靠空间囤货暴富",
                    "author": "林晚枝",
                    "rank": 4,
                    "read_count": 86000,
                    "score": 9.4,
                    "favorites": 18900,
                    "word_count": 192000,
                    "published_at": "2026-12-12",
                    "tags": ["重生", "年代", "空间", "囤货", "军婚"],
                    "intro": "前世被渣男一家吸血致死，重生八零她当众退婚搬空库房，转身随军发家致富。",
                },
                {
                    "book_id": "7400000000000000002",
                    "title": "长篇老书稳定在榜",
                    "author": "测试作者乙",
                    "rank": 4,
                    "read_count": 355000,
                    "score": 8.9,
                    "favorites": 58000,
                    "word_count": 685000,
                    "published_at": "2025-11-01",
                    "tags": ["豪门", "甜宠"],
                    "intro": "用于验证超过30万字不会被误判为黑马。",
                },
            ],
        }],
    }
    sample_male_yest = {
        "date": yest.strftime("%Y-%m-%d"),
        "channel": "male",
        "rank_type": "read",
        "categories": [{
            "category_name": "都市脑洞",
            "books": [
                {
                    "book_id": "7400000000000000003",
                    "title": "让你送外卖，没让你把系统送成首富",
                    "author": "北风吹麦",
                    "rank": 22,
                    "read_count": 61000,
                    "score": 9.2,
                    "favorites": 15200,
                    "word_count": 240000,
                    "published_at": "2026-12-02",
                    "tags": ["系统", "神豪", "脑洞", "逆袭"],
                    "intro": "开局绑定情绪打赏系统，每次准时送餐都能触发百倍返现。",
                },
            ],
        }],
    }
    sample_male_today = {
        "date": today.strftime("%Y-%m-%d"),
        "channel": "male",
        "rank_type": "read",
        "categories": [{
            "category_name": "都市脑洞",
            "books": [
                {
                    "book_id": "7400000000000000003",
                    "title": "让你送外卖，没让你把系统送成首富",
                    "author": "北风吹麦",
                    "rank": 9,
                    "read_count": 73000,
                    "score": 9.3,
                    "favorites": 17600,
                    "word_count": 248000,
                    "published_at": "2026-12-02",
                    "tags": ["系统", "神豪", "脑洞", "逆袭"],
                    "intro": "开局绑定情绪打赏系统，每次准时送餐都能触发百倍返现。",
                },
            ],
        }],
    }

    p1 = demo_dir / f"fanqie_female_new_ranks_{y_tag}.json"
    p2 = demo_dir / f"fanqie_female_new_ranks_{t_tag}.json"
    p3 = demo_dir / f"fanqie_male_read_ranks_{y_tag}.json"
    p4 = demo_dir / f"fanqie_male_read_ranks_{t_tag}.json"
    p1.write_text(json.dumps(sample_yest, ensure_ascii=False, indent=2), encoding="utf-8")
    p2.write_text(json.dumps(sample_today, ensure_ascii=False, indent=2), encoding="utf-8")
    p3.write_text(json.dumps(sample_male_yest, ensure_ascii=False, indent=2), encoding="utf-8")
    p4.write_text(json.dumps(sample_male_today, ensure_ascii=False, indent=2), encoding="utf-8")
    return p1, p2


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=f"旧句子·番茄扫版日报脚本 ({VERSION})")
    parser.add_argument("--data-dir", type=Path, default=Path("data"), help="快照目录（默认: ./data）")
    parser.add_argument("--today", type=Path, default=None, help="手动指定今日快照 JSON")
    parser.add_argument("--yesterday", type=Path, default=None, help="手动指定昨日快照 JSON")
    parser.add_argument("--out", type=Path, default=None, help="输出 Excel 路径（默认: ./reports/番茄扫榜日报_YYYY-MM-DD.xlsx）")
    parser.add_argument("--export-web-json", type=Path, default=None, help="把合并后的结果输出为网页工作台 data 目录（写入 today.json / yesterday.json）")
    parser.add_argument("--force-rotate", action="store_true", help="导出 today.json 时强制把旧 today.json 轮换为 yesterday.json")
    parser.add_argument("--max-words", type=float, default=30.0, help="黑马字数上限（万字，默认 30）")
    parser.add_argument("--min-read-delta", type=int, default=20000, help="黑马最低单日在读增量（默认 20000）")
    parser.add_argument("--min-rank-jump", type=int, default=10, help="黑马最低排名跃升位数（默认 10）")
    parser.add_argument("--allow-unknown-words", action="store_true", help="当上游快照缺少字数字段时，仍按在读增量/排名跃升判定黑马")
    parser.add_argument("--top-keywords", type=int, default=30, help="高频热词统计数量（默认 30）")
    parser.add_argument("--demo", action="store_true", help="在指定 --data-dir 中生成 2 日多文件测试快照并运行全流程")
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    args = build_parser().parse_args(argv)

    if args.demo:
        generate_demo_snapshots(args.data_dir)
        print(f"[INFO] 已在 {args.data_dir} 生成 2 日演示快照（含女频新书榜 + 男频阅读榜）。")

    if args.today is not None:
        today_date, today_books = load_snapshot_file(args.today)
        today_books = deduplicate_books(today_books)
        yesterday_pair = None
        if args.yesterday is not None:
            y_date, y_books = load_snapshot_file(args.yesterday)
            yesterday_pair = (y_date, deduplicate_books(y_books))
    else:
        (today_date, today_books), yesterday_pair = discover_snapshots(args.data_dir)

    if args.export_web_json is not None:
        export_web_snapshots(
            out_dir=args.export_web_json,
            today_date=today_date,
            today_books=today_books,
            yesterday_pair=yesterday_pair,
            force_rotate=args.force_rotate,
        )
        print(f"[INFO] 已导出网页快照至 {args.export_web_json / 'today.json'}")

    y_books = yesterday_pair[1] if yesterday_pair else None
    compared = compare_snapshots(
        today_books=today_books,
        yesterday_books=y_books,
        max_words=args.max_words,
        min_read_delta=args.min_read_delta,
        min_rank_jump=args.min_rank_jump,
        allow_unknown_words=args.allow_unknown_words,
    )
    hotwords = extract_hot_keywords(compared, top_n=args.top_keywords)

    out_path = args.out or (Path("reports") / f"番茄扫榜日报_{today_date or dt.date.today().isoformat()}.xlsx")
    engine = export_excel_report(compared, hotwords, out_path)

    dh_count = sum(1 for b in compared if b["is_dark_horse"])
    unknown_wc = sum(1 for b in compared if b["word_count_wan"] is None)
    print(f"[OK] {VERSION} 日报生成完成：{out_path}（引擎: {engine}）")
    print(f"     快照日期: {today_date} | 对比昨日: {yesterday_pair[0] if yesterday_pair else '无'}")
    print(f"     总书目: {len(compared)} | 命中黑马: {dh_count} | 缺字数书目: {unknown_wc} | 热词: {len(hotwords)}")
    if unknown_wc == len(compared) and compared and not args.allow_unknown_words:
        print("     [TIP] 当前快照未含字数字段，若仍需按在读/排名筛选黑马，可加 --allow-unknown-words。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
