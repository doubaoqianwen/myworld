# -*- coding: utf-8 -*-
"""Excel 读取与列识别。"""

import io
import re
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd


REASON_CANDIDATES = ("奖励原因", "故障原因", "原因", "故障奖励原因")
WORKSHOP_CANDIDATES = ("受奖人车间或科室", "受奖人车间", "车间", "部门")
PERSON_CANDIDATES = ("受奖人", "姓名", "人员")
AMOUNT_CANDIDATES = ("奖励金额", "金额", "奖金")
NAME_COL_CANDIDATES = ("姓名", "名字", "人员")


def _norm(s: Any) -> str:
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    t = str(s).strip()
    return " ".join(t.split())


def _find_col(columns: List[str], candidates: Tuple[str, ...]) -> Optional[str]:
    cols = [_norm(c) for c in columns]
    for cand in candidates:
        for i, c in enumerate(cols):
            if c == cand or cand in c:
                return columns[i]
    return None


def _find_reward_person_col(columns: List[str]) -> Optional[str]:
    """
    定位导入表中的「受奖人」列（人员姓名）。
    不得把「受奖人车间或科室」等表头误判为受奖人（避免「受奖人」作为子串匹配到车间列）。
    """
    cols = list(columns)
    norms = [_norm(c) for c in cols]
    exact = ("受奖人", "姓名", "人员", "获奖人", "职工姓名", "职工")
    for ex in exact:
        for i, n in enumerate(norms):
            if n == ex:
                return cols[i]
    fuzzy = ("受奖人", "姓名", "人员")
    for cand in fuzzy:
        for i, n in enumerate(norms):
            if cand in n and "车间" not in n and "科室" not in n:
                return cols[i]
    return None


def read_excel_bytes(data: bytes, filename: str) -> pd.DataFrame:
    lower = filename.lower()
    buf = io.BytesIO(data)
    if lower.endswith(".xlsx") or lower.endswith(".xlsm"):
        return pd.read_excel(buf, engine="openpyxl")
    if lower.endswith(".xls"):
        try:
            return pd.read_excel(buf, engine="calamine")
        except ImportError as e:
            raise ImportError(
                "读取 .xls 需要安装 python-calamine：pip install python-calamine"
            ) from e
    raise ValueError("仅支持 .xls 或 .xlsx 文件")


def parse_reward_sheet(df: pd.DataFrame) -> List[dict]:
    """解析故障奖励表，返回标准化的行。"""
    df = df.copy()
    df.columns = [_norm(c) for c in df.columns]
    # 若首行像表头被读成数据，尝试用第一行作为列名
    col_reason = _find_col(list(df.columns), REASON_CANDIDATES)
    if col_reason is None and len(df) > 0:
        first = df.iloc[0].astype(str).map(_norm).tolist()
        cr = _find_col(first, REASON_CANDIDATES)
        if cr is not None:
            df.columns = [_norm(x) for x in df.iloc[0].tolist()]
            df = df.iloc[1:].reset_index(drop=True)
    col_reason = _find_col(list(df.columns), REASON_CANDIDATES)
    col_ws = _find_col(list(df.columns), WORKSHOP_CANDIDATES)
    col_person = _find_reward_person_col(list(df.columns))
    col_amt = _find_col(list(df.columns), AMOUNT_CANDIDATES)
    if not all([col_reason, col_ws, col_person, col_amt]):
        raise ValueError(
            "未找到必需列，请包含：奖励/故障原因、受奖人车间或科室、受奖人（人员姓名）、奖励金额（列名可含多余空格）"
        )
    rows: List[dict] = []
    for _, r in df.iterrows():
        reason = _norm(r.get(col_reason))
        ws = _norm(r.get(col_ws))
        person = _norm(r.get(col_person))
        amt_raw = r.get(col_amt)
        try:
            if pd.isna(amt_raw) or _norm(amt_raw) == "":
                continue
            amount = float(amt_raw)
        except (TypeError, ValueError):
            continue
        if not person:
            continue
        rows.append(
            {
                "reason": reason,
                "workshop": ws,
                "person": person,
                "amount": amount,
            }
        )
    return rows


def parse_personnel_names(df: pd.DataFrame) -> List[str]:
    df = df.copy()
    df.columns = [_norm(c) for c in df.columns]
    name_col = _find_col(list(df.columns), NAME_COL_CANDIDATES)
    if name_col is None and len(df) > 0:
        first = [_norm(x) for x in df.iloc[0].tolist()]
        nc = _find_col(first, NAME_COL_CANDIDATES)
        if nc is not None:
            df.columns = [_norm(x) for x in df.iloc[0].tolist()]
            df = df.iloc[1:].reset_index(drop=True)
            name_col = _find_col(list(df.columns), NAME_COL_CANDIDATES)
    if name_col is None:
        raise ValueError("未找到「姓名」列")
    names: List[str] = []
    for _, r in df.iterrows():
        n = _norm(r.get(name_col))
        if n:
            names.append(n)
    return names


def detect_liejian_team(reason: str) -> Optional[str]:
    """从故障/奖励原因中识别 列检X班。"""
    if not reason:
        return None
    m = re.search(r"列检([一二三四1234])班", reason)
    if not m:
        return None
    g = m.group(1)
    num_map = {
        "一": "一",
        "二": "二",
        "三": "三",
        "四": "四",
        "1": "一",
        "2": "二",
        "3": "三",
        "4": "四",
    }
    cn = num_map.get(g)
    if cn is None:
        return None
    return f"列检{cn}班"


def summarize_person_rewards(
    rows: List[dict], lian_gua_threshold: float = 200.0, lian_gua_rate: float = 0.3
) -> List[Dict[str, float]]:
    """
    按人员汇总奖励，修复连挂奖励计算方式：
    连挂奖励必须「逐条计算后再相加」，不能先按人合计金额后乘比例。
    """
    summary: Dict[str, Dict[str, float]] = {}
    for row in rows:
        person = _norm(row.get("person"))
        if not person:
            continue
        try:
            amount = float(row.get("amount"))
        except (TypeError, ValueError):
            continue
        person_row = summary.setdefault(
            person,
            {
                "person": person,
                "reward_count": 0.0,
                "reward_amount": 0.0,
                "lian_gua_amount": 0.0,
            },
        )
        person_row["reward_count"] += 1.0
        person_row["reward_amount"] += amount
        if amount >= lian_gua_threshold:
            person_row["lian_gua_amount"] += amount * lian_gua_rate
    return list(summary.values())


TARGET_WORKSHOP = "董家口南运用车间"
