#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""MSA 测量系统分析计算引擎（AIAG MSA 第四版口径，与网页版 msa-agent 一致）。

纯标准库实现；仅读取 .xlsx 时需要可选依赖 openpyxl。
子命令: auto / grr-crossed / grr-nested / bias / linearity / stability / attribute
输入: .xlsx（模板格式或长表）/ .csv（长表，中英文表头别名）
输出: 默认 Markdown 报告；--json 输出结构化结果。
"""
import argparse
import csv
import json
import math
import os
import re
import sys
from collections import OrderedDict

__version__ = "1.0.0"


class MSAError(Exception):
    pass


# ---------------------------------------------------------------- 基础统计
def mean(a):
    return sum(a) / len(a)


def sd(a):
    if len(a) < 2:
        return 0.0
    m = mean(a)
    return math.sqrt(sum((x - m) ** 2 for x in a) / (len(a) - 1))


def _betacf(a, b, x):
    MAXIT, EPS, FPMIN = 200, 3e-14, 1e-300
    qab, qap, qam = a + b, a + 1.0, a - 1.0
    c, d = 1.0, 1.0 - qab * x / qap
    if abs(d) < FPMIN:
        d = FPMIN
    d = 1.0 / d
    h = d
    for i in range(1, MAXIT + 1):
        m2 = 2 * i
        aa = i * (b - i) * x / ((qam + m2) * (a + m2))
        d = 1.0 + aa * d
        if abs(d) < FPMIN:
            d = FPMIN
        c = 1.0 + aa / c
        if abs(c) < FPMIN:
            c = FPMIN
        d = 1.0 / d
        h *= d * c
        aa = -(a + i) * (qab + i) * x / ((a + m2) * (qap + m2))
        d = 1.0 + aa * d
        if abs(d) < FPMIN:
            d = FPMIN
        c = 1.0 + aa / c
        if abs(c) < FPMIN:
            c = FPMIN
        d = 1.0 / d
        delta = d * c
        h *= delta
        if abs(delta - 1.0) < EPS:
            break
    return h


def betainc(a, b, x):
    """正则化不完全 Beta 函数 I_x(a,b)。"""
    if x <= 0:
        return 0.0
    if x >= 1:
        return 1.0
    bt = math.exp(math.lgamma(a + b) - math.lgamma(a) - math.lgamma(b)
                  + a * math.log(x) + b * math.log(1.0 - x))
    if x < (a + 1.0) / (a + b + 2.0):
        return bt * _betacf(a, b, x) / a
    return 1.0 - bt * _betacf(b, a, 1.0 - x) / b


def t_pvalue(t, df):
    """t 分布双侧 p 值。"""
    if not math.isfinite(t):
        return 0.0
    return betainc(df / 2.0, 0.5, df / (df + t * t))


def f_pvalue(f, d1, d2):
    """F 分布右尾 p 值。"""
    if not (f > 0):
        return 1.0
    if not math.isfinite(f):
        return 0.0
    return betainc(d2 / 2.0, d1 / 2.0, d2 / (d2 + d1 * f))


def verdict_grr(pct_study, pct_tol, ndc):
    pct = max(pct_study, pct_tol or 0)
    if pct > 30:
        return {"level": "bad", "label": "不合格"}
    if pct <= 10 and ndc >= 5:
        return {"level": "ok", "label": "合格"}
    return {"level": "warn", "label": "有条件接受"}


def _tol(usl, lsl):
    return usl - lsl if (usl is not None and lsl is not None and usl > lsl) else None


def _ndc(pv, grr):
    # Minitab: ndc 截断取整且最小为 1
    if grr <= 0:
        return None  # 无穷大（测量变差为 0），JSON 中以 null 表示
    return max(1, math.floor(1.41 * pv / grr))


# ---------------------------------------------------------------- GR&R 交叉
K1 = {2: 0.8862, 3: 0.5908, 4: 0.4857, 5: 0.4299, 6: 0.3946, 7: 0.3698,
      8: 0.3512, 9: 0.3367, 10: 0.3249}
K2 = {2: 0.7071, 3: 0.5231, 4: 0.4467, 5: 0.4030, 6: 0.3742, 7: 0.3534,
      8: 0.3375, 9: 0.3249, 10: 0.3146}
K3 = {2: 0.7071, 3: 0.5231, 4: 0.4467, 5: 0.4030, 6: 0.3742, 7: 0.3534,
      8: 0.3375, 9: 0.3249, 10: 0.3146, 11: 0.3060, 12: 0.2984, 13: 0.2915,
      14: 0.2852, 15: 0.2794, 16: 0.2740, 17: 0.2690, 18: 0.2644, 19: 0.2602,
      20: 0.2563}


def _k_pick(table, n):
    return table[max(min(table), min(max(table), n))]


def _group_grr(rows):
    """rows: [(操作员, 零件, 次数, 测量值)]"""
    ops, parts = [], []
    cells, op_vals, part_vals = {}, {}, {}
    for op, pt, _trial, v in rows:
        op, pt = str(op), str(pt)
        if op not in ops:
            ops.append(op)
        if pt not in parts:
            parts.append(pt)
        cells.setdefault((op, pt), []).append(v)
        op_vals.setdefault(op, []).append(v)
        part_vals.setdefault(pt, []).append(v)
    return ops, parts, cells, op_vals, part_vals


def analyze_grr_avg_range(rows, usl=None, lsl=None):
    ops, parts, cells, op_vals, part_vals = _group_grr(rows)
    a, b = len(ops), len(parts)
    if a < 2 or b < 2:
        raise MSAError("GR&R 至少需要 2 位操作员和 2 个零件。")
    ranges, trial_counts = [], []
    for v in cells.values():
        trial_counts.append(len(v))
        if len(v) >= 2:
            ranges.append(max(v) - min(v))
    if not ranges:
        raise MSAError("GR&R 每个操作员×零件至少需要 2 次测量才能算重复性。")
    r = round(mean(trial_counts))
    r_bar = mean(ranges)
    ev = r_bar * _k_pick(K1, r)
    op_means = [mean(op_vals[op]) for op in ops]
    x_diff = max(op_means) - min(op_means)
    av = math.sqrt(max(0.0, (x_diff * _k_pick(K2, a)) ** 2 - ev * ev / (b * r)))
    grr = math.sqrt(ev * ev + av * av)
    part_means = [mean(part_vals[pt]) for pt in parts]
    rp = max(part_means) - min(part_means)
    pv = rp * _k_pick(K3, b)
    tv = math.sqrt(grr * grr + pv * pv)
    tol = _tol(usl, lsl)
    ndc = _ndc(pv, grr)
    pct = lambda s: s / tv * 100 if tv > 0 else 0.0
    pct_tol = 6 * grr / tol * 100 if tol else None
    return {
        "method": "avgRange", "ops": a, "parts": b, "trials": r, "rBar": r_bar,
        "EV": ev, "AV": av, "GRR": grr, "PV": pv, "TV": tv,
        "xDiff": x_diff, "Rp": rp, "opNames": ops, "opMeans": op_means,
        "partNames": parts, "partMeans": part_means,
        "pctEV": pct(ev), "pctAV": pct(av), "pctGRR": pct(grr), "pctPV": pct(pv),
        "pctTol": pct_tol, "tol": tol, "ndc": ndc,
        "verdict": verdict_grr(pct(grr), pct_tol, ndc if ndc is not None else 999),
    }


def analyze_grr_anova(rows, usl=None, lsl=None, alpha_remove=0.05):
    ops, parts, cells, op_vals, part_vals = _group_grr(rows)
    a, b = len(ops), len(parts)
    if a < 2 or b < 2:
        raise MSAError("ANOVA 至少需要 2 位操作员和 2 个零件。")
    r, balanced = None, True
    for op in ops:
        for pt in parts:
            v = cells.get((op, pt))
            if not v:
                balanced = False
            elif r is None:
                r = len(v)
            elif len(v) != r:
                balanced = False
    if not balanced or r is None or r < 2:
        raise MSAError("ANOVA 法要求平衡数据（每位操作员对每个零件测量次数相同且 ≥2），"
                       "当前数据不平衡，仅给出均值-极差法结果。")
    grand = mean([x[3] for x in rows])
    op_mean = {op: mean(op_vals[op]) for op in ops}
    part_mean = {pt: mean(part_vals[pt]) for pt in parts}
    ss_a = sum(b * r * (op_mean[op] - grand) ** 2 for op in ops)
    ss_b = sum(a * r * (part_mean[pt] - grand) ** 2 for pt in parts)
    ss_ab = ss_e = 0.0
    for op in ops:
        for pt in parts:
            v = cells[(op, pt)]
            cm = mean(v)
            ss_ab += r * (cm - op_mean[op] - part_mean[pt] + grand) ** 2
            ss_e += sum((x - cm) ** 2 for x in v)
    df_a, df_b, df_ab, df_e = a - 1, b - 1, (a - 1) * (b - 1), a * b * (r - 1)
    ms_a, ms_b, ms_ab, ms_e = ss_a / df_a, ss_b / df_b, ss_ab / df_ab, ss_e / df_e
    f_ab = ms_ab / ms_e if ms_e > 0 else math.inf
    p_ab = f_pvalue(f_ab, df_ab, df_e)
    pooled = p_ab > alpha_remove
    ms_ep = None
    if pooled:
        ms_ep = (ss_ab + ss_e) / (df_ab + df_e)
        var_e, var_ab = ms_ep, 0.0
        var_a = max(0.0, (ms_a - ms_ep) / (b * r))
        var_b = max(0.0, (ms_b - ms_ep) / (a * r))
    else:
        var_e = ms_e
        var_ab = max(0.0, (ms_ab - ms_e) / r)
        var_a = max(0.0, (ms_a - ms_ab) / (b * r))
        var_b = max(0.0, (ms_b - ms_ab) / (a * r))
    ev = math.sqrt(var_e)
    av = math.sqrt(var_a + var_ab)
    grr = math.sqrt(var_e + var_a + var_ab)
    pv = math.sqrt(var_b)
    tv = math.sqrt(var_e + var_a + var_ab + var_b)
    tol = _tol(usl, lsl)
    ndc = _ndc(pv, grr)
    pct_s = lambda s: s / tv * 100 if tv > 0 else 0.0
    pct_c = lambda v: v / (tv * tv) * 100 if tv > 0 else 0.0
    pct_tol = 6 * grr / tol * 100 if tol else None
    # 含交互表：操作员/零件 F 以 MS交互 为分母（Minitab 口径）
    f_with = {"A": ms_a / ms_ab if ms_ab > 0 else math.inf,
              "B": ms_b / ms_ab if ms_ab > 0 else math.inf, "AB": f_ab}
    p_with = {"A": f_pvalue(f_with["A"], df_a, df_ab),
              "B": f_pvalue(f_with["B"], df_b, df_ab), "AB": p_ab}
    f_without = p_without = None
    if pooled and ms_ep and ms_ep > 0:
        f_without = {"A": ms_a / ms_ep, "B": ms_b / ms_ep}
        p_without = {"A": f_pvalue(f_without["A"], df_a, df_ab + df_e),
                     "B": f_pvalue(f_without["B"], df_b, df_ab + df_e)}
    return {
        "method": "anova", "ops": a, "parts": b, "trials": r,
        "pooled": pooled, "alphaRemove": alpha_remove, "pAB": p_ab, "fAB": f_ab,
        "fWith": f_with, "pWith": p_with, "fWithout": f_without, "pWithout": p_without,
        "ss": {"A": ss_a, "B": ss_b, "AB": ss_ab, "E": ss_e},
        "df": {"A": df_a, "B": df_b, "AB": df_ab, "E": df_e},
        "ms": {"A": ms_a, "B": ms_b, "AB": ms_ab, "E": ms_e, "Ep": ms_ep},
        "varE": var_e, "varA": var_a, "varAB": var_ab, "varB": var_b,
        "varGRR": var_e + var_a + var_ab, "varTotal": tv * tv,
        "EV": ev, "AV": av, "GRR": grr, "PV": pv, "TV": tv,
        "pctEV": pct_s(ev), "pctAV": pct_s(av), "pctGRR": pct_s(grr), "pctPV": pct_s(pv),
        "contribEV": pct_c(var_e), "contribAV": pct_c(var_a + var_ab),
        "contribGRR": pct_c(var_e + var_a + var_ab), "contribPV": pct_c(var_b),
        "pctTol": pct_tol, "tol": tol, "ndc": ndc,
        "verdict": verdict_grr(pct_s(grr), pct_tol, ndc if ndc is not None else 999),
    }


def analyze_grr_crossed(rows, usl=None, lsl=None, alpha_remove=0.05):
    """交叉型：均值-极差法 + ANOVA 法（ANOVA 不平衡时降级并注明）。"""
    avg = analyze_grr_avg_range(rows, usl, lsl)
    try:
        anova = analyze_grr_anova(rows, usl, lsl, alpha_remove)
        anova_error = None
    except MSAError as e:
        anova, anova_error = None, str(e)
    return {"design": "crossed", "avgRange": avg, "anova": anova,
            "anovaError": anova_error}


# ---------------------------------------------------------------- GR&R 嵌套
def analyze_grr_nested(rows, usl=None, lsl=None):
    ops, op_parts, cells, op_vals = [], {}, {}, {}
    part_owner, dup_parts = {}, []
    for op, pt, _trial, v in rows:
        op, pt = str(op), str(pt)
        if op not in ops:
            ops.append(op)
            op_parts[op] = []
            op_vals[op] = []
        if pt not in op_parts[op]:
            op_parts[op].append(pt)
        if pt in part_owner and part_owner[pt] != op and pt not in dup_parts:
            dup_parts.append(pt)
        part_owner[pt] = op
        cells.setdefault((op, pt), []).append(v)
        op_vals[op].append(v)
    a = len(ops)
    if a < 2:
        raise MSAError("嵌套型 GR&R 至少需要 2 位操作员。")
    if dup_parts:
        raise MSAError(
            "零件编号 %s 同时出现在多位操作员名下——这是交叉设计，不是嵌套设计。"
            "请改用交叉型分析（grr-crossed）；若各操作员测的其实是不同零件，"
            "请把零件编号改成跨操作员不重复（如 A:1–10、B:11–20、C:21–30）后重试。"
            % ("、".join(dup_parts[:5]) + (" 等" if len(dup_parts) > 5 else "")))
    p = len(op_parts[ops[0]])
    r, balanced = None, True
    for op in ops:
        if len(op_parts[op]) != p:
            balanced = False
        for pt in op_parts[op]:
            n = len(cells[(op, pt)])
            if r is None:
                r = n
            elif n != r:
                balanced = False
    if p < 2:
        raise MSAError("嵌套型 GR&R 每位操作员至少需要 2 个零件。")
    if not balanced or r is None or r < 2:
        raise MSAError("嵌套型 GR&R 要求平衡数据（每位操作员的零件数相同、每个零件测量次数相同且 ≥2），"
                       "当前数据不平衡，已拒绝计算（方差分量公式按平衡设计估计）。"
                       "请补齐或删去多余行后重试。")
    grand = mean([x[3] for x in rows])
    op_mean = {op: mean(op_vals[op]) for op in ops}
    ss_a = ss_p = ss_e = 0.0
    for op in ops:
        ss_a += p * r * (op_mean[op] - grand) ** 2
        for pt in op_parts[op]:
            v = cells[(op, pt)]
            cm = mean(v)
            ss_p += r * (cm - op_mean[op]) ** 2
            ss_e += sum((x - cm) ** 2 for x in v)
    df_a, df_p, df_e = a - 1, a * (p - 1), a * p * (r - 1)
    df_t = a * p * r - 1
    ms_a, ms_p, ms_e = ss_a / df_a, ss_p / df_p, ss_e / df_e
    # Minitab 嵌套口径：操作员 F 以 MS零件(操作员) 为分母，零件(操作员) F 以 MS误差 为分母
    f_a = ms_a / ms_p if ms_p > 0 else (math.inf if ms_a > 0 else 0.0)
    f_p = ms_p / ms_e if ms_e > 0 else (math.inf if ms_p > 0 else 0.0)
    var_e = ms_e
    var_part_raw = (ms_p - ms_e) / r
    var_op_raw = (ms_a - ms_p) / (p * r)
    var_part = max(0.0, var_part_raw)
    var_op = max(0.0, var_op_raw)
    ev = math.sqrt(var_e)
    av = math.sqrt(var_op)
    grr = math.sqrt(var_e + var_op)
    pv = math.sqrt(var_part)
    tv = math.sqrt(var_e + var_op + var_part)
    tol = _tol(usl, lsl)
    ndc = _ndc(pv, grr)
    pct_s = lambda s: s / tv * 100 if tv > 0 else 0.0
    pct_c = lambda v: v / (tv * tv) * 100 if tv > 0 else 0.0
    pct_tol = 6 * grr / tol * 100 if tol else None
    return {
        "design": "nested", "method": "nested", "ops": a, "partsPerOp": p,
        "parts": a * p, "trials": r,
        "ss": {"A": ss_a, "P": ss_p, "E": ss_e, "T": ss_a + ss_p + ss_e},
        "df": {"A": df_a, "P": df_p, "E": df_e, "T": df_t},
        "ms": {"A": ms_a, "P": ms_p, "E": ms_e},
        "f": {"A": f_a, "P": f_p},
        "p": {"A": f_pvalue(f_a, df_a, df_p), "P": f_pvalue(f_p, df_p, df_e)},
        "varE": var_e, "varOp": var_op, "varPart": var_part,
        "varGRR": var_e + var_op, "varTotal": tv * tv,
        "opTruncated": var_op_raw < 0, "partTruncated": var_part_raw < 0,
        "EV": ev, "AV": av, "GRR": grr, "PV": pv, "TV": tv,
        "pctEV": pct_s(ev), "pctAV": pct_s(av), "pctGRR": pct_s(grr), "pctPV": pct_s(pv),
        "contribEV": pct_c(var_e), "contribAV": pct_c(var_op),
        "contribGRR": pct_c(var_e + var_op), "contribPV": pct_c(var_part),
        "pctTol": pct_tol, "tol": tol, "ndc": ndc,
        "verdict": verdict_grr(pct_s(grr), pct_tol, ndc if ndc is not None else 999),
    }


# ---------------------------------------------------------------- 偏倚/线性/稳定性/属性
def analyze_bias(values, ref, usl=None, lsl=None):
    if ref is None:
        raise MSAError("偏倚分析缺少参考值，请用 --reference 指定或在模板参数区填写「参考值」。")
    if len(values) < 3:
        raise MSAError("偏倚分析至少需要 3 个测量值。")
    m, s, n = mean(values), sd(values), len(values)
    bias = m - ref
    se = s / math.sqrt(n)
    t = bias / se if se > 0 else (0.0 if bias == 0 else math.inf)
    p = t_pvalue(t, n - 1)
    tol = _tol(usl, lsl)
    pct_tol = abs(bias) / tol * 100 if tol else None
    if p >= 0.05:
        verdict = {"level": "ok", "label": "合格"}
    elif pct_tol is not None and pct_tol > 10:
        verdict = {"level": "bad", "label": "不合格"}
    else:
        verdict = {"level": "warn", "label": "有条件接受"}
    return {"n": n, "mean": m, "sd": s, "ref": ref, "bias": bias, "t": t, "p": p,
            "pctTol": pct_tol, "tol": tol, "verdict": verdict}


def analyze_linearity(rows):
    """rows: [(参考值, 测量值)]"""
    if len(rows) < 6:
        raise MSAError("线性分析数据太少（建议 5 个参考值 × 每值 ≥4 次）。")
    xs = [r[0] for r in rows]
    ys = [r[1] - r[0] for r in rows]
    refs = sorted(set(xs))
    if len(refs) < 3:
        raise MSAError("线性分析至少需要 3 个不同的参考值。")
    mx, my = mean(xs), mean(ys)
    sxx = sum((x - mx) ** 2 for x in xs)
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    syy = sum((y - my) ** 2 for y in ys)
    slope = sxy / sxx
    intercept = my - slope * mx
    ss_res = sum((y - (intercept + slope * x)) ** 2 for x, y in zip(xs, ys))
    r2 = 1 - ss_res / syy if syy > 0 else 0.0
    n = len(xs)
    se_slope = math.sqrt(ss_res / (n - 2) / sxx) if n > 2 else 0.0
    t = slope / se_slope if se_slope > 0 else 0.0
    se_int = math.sqrt(ss_res / (n - 2) * (1.0 / n + mx * mx / sxx)) if n > 2 else 0.0
    t_int = intercept / se_int if se_int > 0 else 0.0
    pct_lin = abs(slope) * 100
    if pct_lin <= 5:
        verdict = {"level": "ok", "label": "合格"}
    elif pct_lin <= 10:
        verdict = {"level": "warn", "label": "有条件接受"}
    else:
        verdict = {"level": "bad", "label": "不合格"}
    by_ref = []
    for ref in refs:
        vs = [r[1] for r in rows if r[0] == ref]
        by_ref.append({"ref": ref, "n": len(vs), "mean": mean(vs),
                       "bias": mean(vs) - ref})
    return {"n": n, "slope": slope, "intercept": intercept, "r2": r2,
            "t": t, "p": t_pvalue(t, n - 2),
            "tIntercept": t_int, "pIntercept": t_pvalue(t_int, n - 2),
            "pctLinearity": pct_lin, "byRef": by_ref, "verdict": verdict}


XBAR_CONST = {2: (1.880, 0, 3.267), 3: (1.023, 0, 2.574), 4: (0.729, 0, 2.282),
              5: (0.577, 0, 2.115), 6: (0.483, 0, 2.004), 7: (0.419, 0.076, 1.924),
              8: (0.373, 0.136, 1.864), 9: (0.337, 0.184, 1.816),
              10: (0.308, 0.223, 1.777)}


def analyze_stability(rows):
    """rows: [(子组, 测量值)]，按时间顺序。"""
    order, groups = [], OrderedDict()
    for k, v in rows:
        k = str(k)
        if k not in groups:
            order.append(k)
            groups[k] = []
        groups[k].append(v)
    if len(order) < 5:
        raise MSAError("稳定性分析至少需要 5 个子组（建议 15–20 个）。")
    min_size = min(len(groups[k]) for k in order)
    if min_size < 2:
        raise MSAError("稳定性每个子组至少需要 2 个测量值。")
    n = min(min_size, 10)
    truncated = any(len(groups[k]) > n for k in order)
    subs = []
    for k in order:
        v = groups[k][:n]
        subs.append({"name": k, "values": v, "xbar": mean(v),
                     "range": max(v) - min(v)})
    xbb = mean([s["xbar"] for s in subs])
    r_bar = mean([s["range"] for s in subs])
    a2, d3, d4 = XBAR_CONST[n]
    ucl_x, lcl_x = xbb + a2 * r_bar, xbb - a2 * r_bar
    ucl_r, lcl_r = d4 * r_bar, d3 * r_bar
    for s in subs:
        s["oocX"] = s["xbar"] > ucl_x or s["xbar"] < lcl_x
        s["oocR"] = s["range"] > ucl_r or s["range"] < lcl_r
    ooc = [s["name"] for s in subs if s["oocX"] or s["oocR"]]
    verdict = ({"level": "ok", "label": "稳定"} if not ooc
               else {"level": "bad", "label": "不稳定"})
    return {"subs": subs, "n": n, "truncated": truncated, "xbb": xbb, "rBar": r_bar,
            "uclX": ucl_x, "lclX": lcl_x, "uclR": ucl_r, "lclR": lcl_r,
            "ooc": ooc, "verdict": verdict}


def norm_judge(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return True if v == 1 else (False if v == 0 else None)
    s = str(v).strip().lower()
    if s in ("不合格", "ng", "fail", "不良", "不通过", "0", "false", "no"):
        return False
    if s in ("合格", "ok", "pass", "良品", "通过", "1", "true", "yes"):
        return True
    return None


def _kappa(pairs):
    n = len(pairs)
    if not n:
        return None
    po = sum(1 for j, s in pairs if j == s) / n
    pj = sum(1 for j, _ in pairs if j) / n
    ps = sum(1 for _, s in pairs if s) / n
    pe = pj * ps + (1 - pj) * (1 - ps)
    return 1.0 if pe >= 1 else (po - pe) / (1 - pe)


def _fleiss_kappa(groups):
    usable = [g for g in groups if len(g) >= 2]
    if not usable:
        return None
    total_ratings = total_true = 0
    p_sum = 0.0
    for g in usable:
        n = len(g)
        k = sum(1 for x in g if x)
        total_ratings += n
        total_true += k
        p_sum += (k * k + (n - k) * (n - k) - n) / (n * (n - 1))
    p_bar = p_sum / len(usable)
    p_true = total_true / total_ratings
    pe = p_true * p_true + (1 - p_true) * (1 - p_true)
    return 1.0 if pe >= 1 else (p_bar - pe) / (1 - pe)


def _attr_stats(rows):
    """rows: [(检验员, 零件, 判定bool, 标准bool)]"""
    total = len(rows)
    correct = sum(1 for r in rows if r[2] == r[3])
    std_bad = [r for r in rows if not r[3]]
    std_good = [r for r in rows if r[3]]
    miss = (sum(1 for r in std_bad if r[2]) / len(std_bad) * 100) if std_bad else None
    false_alarm = (sum(1 for r in std_good if not r[2]) / len(std_good) * 100) if std_good else None
    by_part = OrderedDict()
    for r in rows:
        by_part.setdefault((r[0], r[1]), []).append(r)
    keys = list(by_part)
    within = (sum(1 for k in keys
                  if all(r[2] == by_part[k][0][2] for r in by_part[k]))
              / len(keys) * 100) if keys else None
    vs_std = (sum(1 for k in keys if all(r[2] == r[3] for r in by_part[k]))
              / len(keys) * 100) if keys else None
    return {
        "total": total,
        "effectiveness": correct / total * 100 if total else None,
        "miss": miss, "falseAlarm": false_alarm,
        "within": within, "vsStd": vs_std,
        "kappa": _kappa([(r[2], r[3]) for r in rows]),
        "fleissVsStd": _fleiss_kappa(
            [[r[2] for r in by_part[k]] + [by_part[k][0][3]] for k in keys]),
    }


def analyze_attribute(rows):
    if len(rows) < 10:
        raise MSAError("属性一致性数据太少（建议 3 位检验员 × 20 个零件 × 每件判 2 次）。")
    inspectors = []
    for r in rows:
        if r[0] not in inspectors:
            inspectors.append(r[0])
    per = []
    for ins in inspectors:
        s = _attr_stats([r for r in rows if r[0] == ins])
        s["name"] = ins
        per.append(s)
    overall = _attr_stats(rows)
    part_keys = []
    for r in rows:
        if r[1] not in part_keys:
            part_keys.append(r[1])
    part_groups = [[r for r in rows if r[1] == pt] for pt in part_keys]
    overall["between"] = (sum(1 for v in part_groups
                               if all(r[2] == v[0][2] for r in v))
                          / len(part_groups) * 100) if part_groups else None
    overall["allVsStd"] = (sum(1 for v in part_groups
                                if all(r[2] == r[3] for r in v))
                           / len(part_groups) * 100) if part_groups else None
    overall["fleissBetween"] = _fleiss_kappa([[r[2] for r in v] for v in part_groups])
    overall["fleissAllVsStd"] = _fleiss_kappa(
        [[r[2] for r in v] + [v[0][3]] for v in part_groups])
    eff, miss, fa = overall["effectiveness"], overall["miss"], overall["falseAlarm"]
    if eff < 80 or (miss is not None and miss > 10) or (fa is not None and fa > 10):
        verdict = {"level": "bad", "label": "不合格"}
    elif eff >= 90 and (miss is None or miss <= 2) and (fa is None or fa <= 5):
        verdict = {"level": "ok", "label": "合格"}
    else:
        verdict = {"level": "warn", "label": "有条件接受"}
    return {"per": per, "overall": overall, "verdict": verdict}


# ---------------------------------------------------------------- 输入解析
def _cell_str(v):
    return "" if v is None else str(v).strip()


def _cell_num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) if math.isfinite(v) else None
    if v is None:
        return None
    s = str(v).strip()
    if not s:
        return None
    try:
        n = float(s)
    except ValueError:
        return None
    return n if math.isfinite(n) else None


def _is_empty_row(r):
    return not r or all(v is None or _cell_str(v) == "" for v in r)


def _sheet_params(rows):
    params = {}
    for r in rows:
        if not r:
            continue
        for i in range(len(r) - 1):
            label = _cell_str(r[i]).upper()
            if label in ("USL", "LSL", "参考值", "REFERENCE"):
                v = _cell_num(r[i + 1])
                if v is not None:
                    params["参考值" if label == "REFERENCE" else label] = v
    return params


def _find_header(rows, keywords):
    for i, r in enumerate(rows):
        texts = [_cell_str(c) for c in (r or [])]
        if all(any(k in t for t in texts) for k in keywords):
            cols = {k: next(j for j, t in enumerate(texts) if k in t)
                    for k in keywords}
            return i, cols
    return None


def parse_template_sheets(sheets):
    """sheets: {表名: 二维数组} → (data, warnings)，与网页版 parseSheets 同口径。"""
    data, warnings = {}, []

    def pick(patterns, exclude=None):
        for name in sheets:
            if exclude and re.search(exclude, name, re.I):
                continue
            if any(re.search(p, name, re.I) for p in patterns):
                return name, sheets[name] or []
        return None

    def parse_grr_rows(sheet, label):
        name, rows = sheet
        h = _find_header(rows, ["操作员", "零件", "测量值"])
        if not h:
            warnings.append("「%s」表未找到表头（操作员/零件/测量值），已跳过%s。"
                            % (name, label))
            return None
        hrow, cols = h
        out, skipped = [], 0
        for idx, r in enumerate(rows[hrow + 1:]):
            if _is_empty_row(r):
                continue
            v = _cell_num(r[cols["测量值"]]) if cols["测量值"] < len(r) else None
            op = _cell_str(r[cols["操作员"]]) if cols["操作员"] < len(r) else ""
            pt = _cell_str(r[cols["零件"]]) if cols["零件"] < len(r) else ""
            if v is None or not op or not pt:
                skipped += 1
                continue
            out.append((op, pt, idx + 1, v))
        if skipped:
            warnings.append("「%s」表跳过 %d 行（操作员/零件为空或测量值非数字）。"
                            % (name, skipped))
        return {"rows": out, "params": _sheet_params(rows)} if out else None

    s = pick([r"嵌套", r"nested"])
    if s:
        nd = parse_grr_rows(s, "嵌套型 GR&R")
        if nd:
            data["grrNested"] = nd
    s = pick([r"GR&R", r"GRR", r"重复"], exclude=r"嵌套|nested")
    if s:
        cd = parse_grr_rows(s, " GR&R")
        if cd:
            data["grr"] = cd

    s = pick([r"偏倚", r"bias"])
    if s:
        name, rows = s
        h = _find_header(rows, ["测量值"])
        if not h:
            warnings.append("「%s」表未找到表头（测量值），已跳过偏倚。" % name)
        else:
            hrow, cols = h
            vals, skipped = [], 0
            for r in rows[hrow + 1:]:
                if _is_empty_row(r):
                    continue
                v = _cell_num(r[cols["测量值"]]) if cols["测量值"] < len(r) else None
                if v is None:
                    skipped += 1
                    continue
                vals.append(v)
            if skipped:
                warnings.append("「%s」表跳过 %d 行（测量值非数字）。" % (name, skipped))
            if vals:
                data["bias"] = {"values": vals, "params": _sheet_params(rows)}

    s = pick([r"线性", r"linear"])
    if s:
        name, rows = s
        h = _find_header(rows, ["参考值", "测量值"])
        if not h:
            warnings.append("「%s」表未找到表头（参考值/测量值），已跳过线性。" % name)
        else:
            hrow, cols = h
            lr, skipped = [], 0
            for r in rows[hrow + 1:]:
                if _is_empty_row(r):
                    continue
                x = _cell_num(r[cols["参考值"]]) if cols["参考值"] < len(r) else None
                y = _cell_num(r[cols["测量值"]]) if cols["测量值"] < len(r) else None
                if x is None or y is None:
                    skipped += 1
                    continue
                lr.append((x, y))
            if skipped:
                warnings.append("「%s」表跳过 %d 行（参考值或测量值非数字）。"
                                % (name, skipped))
            if lr:
                data["linear"] = {"rows": lr, "params": _sheet_params(rows)}

    s = pick([r"稳定", r"stability"])
    if s:
        name, rows = s
        h = _find_header(rows, ["子组", "测量值"])
        if not h:
            warnings.append("「%s」表未找到表头（子组/测量值），已跳过稳定性。" % name)
        else:
            hrow, cols = h
            sr, skipped = [], 0
            for r in rows[hrow + 1:]:
                if _is_empty_row(r):
                    continue
                v = _cell_num(r[cols["测量值"]]) if cols["测量值"] < len(r) else None
                grp = _cell_str(r[cols["子组"]]) if cols["子组"] < len(r) else ""
                if v is None or not grp:
                    skipped += 1
                    continue
                sr.append((grp, v))
            if skipped:
                warnings.append("「%s」表跳过 %d 行（子组为空或测量值非数字）。"
                                % (name, skipped))
            if sr:
                data["stability"] = {"rows": sr, "params": _sheet_params(rows)}

    s = pick([r"属性", r"attribute"])
    if s:
        name, rows = s
        h = _find_header(rows, ["检验员", "零件", "判定", "标准"])
        if not h:
            warnings.append("「%s」表未找到表头（检验员/零件/判定/标准判定），"
                            "已跳过属性一致性。" % name)
        else:
            hrow, cols = h
            judge_col = -1
            for i, c in enumerate(rows[hrow] or []):
                t = _cell_str(c)
                if "判定" in t and "标准" not in t and judge_col < 0:
                    judge_col = i
            if judge_col < 0:
                judge_col = cols["判定"]
            ar, skipped = [], 0
            for r in rows[hrow + 1:]:
                if _is_empty_row(r):
                    continue
                ins = _cell_str(r[cols["检验员"]]) if cols["检验员"] < len(r) else ""
                pt = _cell_str(r[cols["零件"]]) if cols["零件"] < len(r) else ""
                j = norm_judge(r[judge_col]) if judge_col < len(r) else None
                std = norm_judge(r[cols["标准"]]) if cols["标准"] < len(r) else None
                if not ins or not pt or j is None or std is None:
                    skipped += 1
                    continue
                ar.append((ins, pt, j, std))
            if skipped:
                warnings.append("「%s」表跳过 %d 行（判定无法识别，请填合格/不合格）。"
                                % (name, skipped))
            if ar:
                data["attribute"] = {"rows": ar, "params": _sheet_params(rows)}
    return data, warnings


# 长表表头别名（中英文）。顺序即匹配优先级：先精确、后包含。
ALIASES = {
    "operator": ["操作员", "评价人", "operator", "appraiser"],
    "inspector": ["检验员", "inspector", "appraiser", "评价人", "操作员"],
    "part": ["零件", "部件", "样品", "part", "item", "sample"],
    "trial": ["测量次数", "次数", "trial", "replicate", "rep"],
    "value": ["测量值", "测量结果", "数值", "measurement", "value", "reading"],
    "reference": ["参考值", "标准值", "reference", "ref"],
    "subgroup": ["子组", "分组", "subgroup", "group"],
    "judge": ["判定", "检验结果", "judgment", "judgement", "judge"],
    "standard": ["标准判定", "标准", "standardjudgment", "standard", "truth"],
}


def _norm_header(s):
    return re.sub(r"[\s_\-（）()]+", "", _cell_str(s).lower())


def map_columns(header):
    """表头行 → {字段: 列号}。精确别名优先，其次包含匹配；标准判定列不被判定抢占。"""
    normed = [_norm_header(c) for c in header]
    cols, used = {}, set()
    # 先占住 standard，避免 judge 的「判定」包含匹配抢走「标准判定」
    order = ["standard", "judge", "operator", "inspector", "part", "trial",
             "reference", "subgroup", "value"]
    for field in order:
        aliases = [_norm_header(a) for a in ALIASES[field]]
        found = None
        for i, t in enumerate(normed):
            if i not in used and t in aliases:
                found = i
                break
        if found is None:
            for i, t in enumerate(normed):
                if i not in used and t and any(a in t for a in aliases):
                    found = i
                    break
        if found is not None:
            cols[field] = found
            used.add(found)
    return cols


def parse_long_table(rows):
    """二维数组（首行为表头）→ (kind, payload, warnings)。
    kind: grr / bias / linear / stability / attribute / None"""
    rows = [r for r in rows if not _is_empty_row(r)]
    if len(rows) < 2:
        return None, None, ["数据行太少（至少需要表头 + 1 行数据）。"]
    # 表头可能不在第一行（上方有标题/参数行）：找别名命中最多的一行
    best_i, best_cols, best_score = 0, {}, -1
    for i in range(min(10, len(rows))):
        cols = map_columns(rows[i])
        score = len([k for k in cols if k in
                     ("operator", "part", "value", "judge", "standard",
                      "reference", "subgroup", "inspector")])
        if score > best_score:
            best_i, best_cols, best_score = i, cols, score
    cols, body = best_cols, rows[best_i + 1:]
    warnings = []
    params = _sheet_params(rows[:best_i + 1])

    def cell(r, field):
        i = cols.get(field)
        return r[i] if i is not None and i < len(r) else None

    if "judge" in cols and "standard" in cols and "part" in cols:
        out, skipped = [], 0
        for r in body:
            ins = _cell_str(cell(r, "inspector")) or _cell_str(cell(r, "operator"))
            pt = _cell_str(cell(r, "part"))
            j, std = norm_judge(cell(r, "judge")), norm_judge(cell(r, "standard"))
            if not ins or not pt or j is None or std is None:
                skipped += 1
                continue
            out.append((ins, pt, j, std))
        if skipped:
            warnings.append("跳过 %d 行（检验员/零件为空或判定无法识别）。" % skipped)
        return ("attribute", {"rows": out, "params": params}, warnings) if out else (None, None, warnings)

    if "operator" in cols and "part" in cols and "value" in cols:
        out, skipped = [], 0
        for idx, r in enumerate(body):
            v = _cell_num(cell(r, "value"))
            op, pt = _cell_str(cell(r, "operator")), _cell_str(cell(r, "part"))
            if v is None or not op or not pt:
                skipped += 1
                continue
            out.append((op, pt, idx + 1, v))
        if skipped:
            warnings.append("跳过 %d 行（操作员/零件为空或测量值非数字）。" % skipped)
        return ("grr", {"rows": out, "params": params}, warnings) if out else (None, None, warnings)

    if "reference" in cols and "value" in cols:
        out, skipped = [], 0
        for r in body:
            x, y = _cell_num(cell(r, "reference")), _cell_num(cell(r, "value"))
            if x is None or y is None:
                skipped += 1
                continue
            out.append((x, y))
        if skipped:
            warnings.append("跳过 %d 行（参考值或测量值非数字）。" % skipped)
        if not out:
            return None, None, warnings
        if len(set(x for x, _ in out)) >= 3:
            return "linear", {"rows": out, "params": params}, warnings
        params.setdefault("参考值", out[0][0])
        return "bias", {"values": [y for _, y in out], "params": params}, warnings

    if "subgroup" in cols and "value" in cols:
        out, skipped = [], 0
        for r in body:
            v = _cell_num(cell(r, "value"))
            grp = _cell_str(cell(r, "subgroup"))
            if v is None or not grp:
                skipped += 1
                continue
            out.append((grp, v))
        if skipped:
            warnings.append("跳过 %d 行（子组为空或测量值非数字）。" % skipped)
        return ("stability", {"rows": out, "params": params}, warnings) if out else (None, None, warnings)

    if "value" in cols:
        vals = [v for v in (_cell_num(cell(r, "value")) for r in body) if v is not None]
        if vals:
            return "bias", {"values": vals, "params": params}, warnings

    return None, None, warnings + [
        "无法识别表头。支持的长表列（中英文均可）：操作员/零件/测量值（GR&R）、"
        "检验员/零件/判定/标准判定（属性）、参考值/测量值（线性或偏倚）、"
        "子组/测量值（稳定性）、测量值（偏倚，需 --reference）。"]


def detect_grr_design(rows):
    """零件编号跨操作员重复 → crossed；每人不同零件 → nested。"""
    owner = {}
    for op, pt, _t, _v in rows:
        if pt in owner and owner[pt] != op:
            return "crossed"
        owner[pt] = op
    return "nested"


def read_csv_rows(path):
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        sample = f.read(8192)
        f.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",\t;")
        except csv.Error:
            dialect = csv.excel
        return [list(r) for r in csv.reader(f, dialect)]


def read_xlsx_sheets(path):
    try:
        import openpyxl
    except ImportError:
        raise MSAError("读取 .xlsx 需要 openpyxl：请先 `pip install openpyxl`，"
                       "或把数据另存为 CSV 长表后重试。")
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sheets = {}
    for ws in wb.worksheets:
        sheets[ws.title] = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return sheets


def load_input(path):
    """→ (template_data 或 None, long_kind, long_payload, warnings)"""
    if not os.path.isfile(path):
        raise MSAError("文件不存在：%s" % path)
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        sheets = read_xlsx_sheets(path)
        data, warnings = parse_template_sheets(sheets)
        if data:
            return data, None, None, warnings
        # 不是模板格式：逐表按长表识别，取第一个能识别的
        for name, rows in sheets.items():
            kind, payload, w = parse_long_table(rows)
            if kind:
                return None, kind, payload, warnings + w
        raise MSAError("Excel 中未找到可识别的 MSA 数据表（模板工作表或长表）。"
                       "模板见 assets/MSA数据模板.xlsx。")
    if ext in (".csv", ".tsv", ".txt"):
        kind, payload, warnings = parse_long_table(read_csv_rows(path))
        if not kind:
            raise MSAError("；".join(warnings) or "无法识别 CSV 结构。")
        return None, kind, payload, warnings
    raise MSAError("不支持的文件类型 %s，请提供 .xlsx 或 .csv。" % (ext or "(无扩展名)"))


# ---------------------------------------------------------------- 调度
def _params(payload, args):
    p = dict(payload.get("params") or {})
    usl = args.usl if args.usl is not None else p.get("USL")
    lsl = args.lsl if args.lsl is not None else p.get("LSL")
    ref = args.reference if args.reference is not None else p.get("参考值")
    return usl, lsl, ref


def run_one(kind, payload, args):
    """kind: grrCrossed/grrNested/bias/linear/stability/attribute → 结果 dict"""
    usl, lsl, ref = _params(payload, args)
    if kind == "grrCrossed":
        return analyze_grr_crossed(payload["rows"], usl, lsl, args.alpha_remove)
    if kind == "grrNested":
        return analyze_grr_nested(payload["rows"], usl, lsl)
    if kind == "bias":
        return analyze_bias(payload["values"], ref, usl, lsl)
    if kind == "linear":
        return analyze_linearity(payload["rows"])
    if kind == "stability":
        return analyze_stability(payload["rows"])
    if kind == "attribute":
        return analyze_attribute(payload["rows"])
    raise MSAError("未知分析类型：%s" % kind)


TITLES = {
    "grrCrossed": "GR&R 交叉型（量具重复性与再现性）",
    "grrNested": "GR&R 嵌套型（破坏性测量）",
    "bias": "偏倚分析",
    "linear": "线性分析",
    "stability": "稳定性分析（Xbar-R）",
    "attribute": "属性一致性分析",
}
TEMPLATE_KEYS = [("grr", "grrCrossed"), ("grrNested", "grrNested"),
                 ("bias", "bias"), ("linear", "linear"),
                 ("stability", "stability"), ("attribute", "attribute")]


def run_command(cmd, path, args):
    """→ (analyses, warnings)；analyses: [{type,title,result|error}]"""
    data, long_kind, payload, warnings = load_input(path)
    analyses = []

    def add(kind, pl):
        try:
            analyses.append({"type": kind, "title": TITLES[kind],
                             "result": run_one(kind, pl, args)})
        except MSAError as e:
            analyses.append({"type": kind, "title": TITLES[kind], "error": str(e)})

    if cmd == "auto":
        if data:
            for key, kind in TEMPLATE_KEYS:
                if key in data:
                    add(kind, data[key])
        else:
            kind = long_kind
            if kind == "grr":
                design = detect_grr_design(payload["rows"])
                warnings.append("自动识别：零件编号%s，判定为%s型 GR&R。"
                                % ("跨操作员重复" if design == "crossed" else "每位操作员不同",
                                   "交叉" if design == "crossed" else "嵌套"))
                kind = "grrCrossed" if design == "crossed" else "grrNested"
            add(kind, payload)
        return analyses, warnings

    want = {"grr-crossed": "grrCrossed", "grr-nested": "grrNested",
            "bias": "bias", "linearity": "linear",
            "stability": "stability", "attribute": "attribute"}[cmd]
    if data:
        key = {v: k for k, v in TEMPLATE_KEYS}[want]
        if key not in data:
            raise MSAError("文件中没有「%s」对应的工作表数据；可用 auto 自动识别，"
                           "或检查模板工作表名。" % TITLES[want])
        add(want, data[key])
    else:
        kind = long_kind
        if kind == "grr":
            kind = "grrCrossed" if want == "grrCrossed" else "grrNested"
            if want not in ("grrCrossed", "grrNested"):
                raise MSAError("数据结构是 GR&R 长表（操作员/零件/测量值），"
                               "与所选分析 %s 不匹配。" % cmd)
        elif kind != want:
            raise MSAError("数据结构识别为「%s」，与所选分析 %s 不匹配；"
                           "可用 auto 自动识别。" % (TITLES.get(kind, kind), cmd))
        add(want, payload)
    return analyses, warnings


# ---------------------------------------------------------------- Markdown 报告
def _fmt(x, digits=None):
    if x is None:
        return "—"
    if isinstance(x, float) and not math.isfinite(x):
        return "∞"
    if digits is not None:
        return "%.*f" % (digits, x)
    ax = abs(x)
    if ax != 0 and (ax < 0.001 or ax >= 100000):
        return "%.3e" % x
    return "%g" % float("%.5g" % x)


def _pct(x):
    return "—" if x is None else "%.1f%%" % x


def _p_fmt(p, eq=False):
    if p is None:
        return "—"
    if p < 0.001:
        return "<0.001"
    return ("=%.3f" if eq else "%.3f") % p


def _grr_eval_table(res, show_contrib, pv_label="PV 零件变差"):
    lines = ["| 来源 | σ | 研究变差 (6σ) | %研究变差 | %贡献 |",
             "|---|---|---|---|---|"]
    def row(name, sigma, pct_study, contrib):
        lines.append("| %s | %s | %s | %s | %s |" % (
            name, _fmt(sigma), _fmt(6 * sigma), _pct(pct_study),
            _pct(contrib) if show_contrib else "—"))
    row("EV 重复性（设备）", res["EV"], res["pctEV"], res.get("contribEV"))
    row("AV 再现性（操作员）", res["AV"], res["pctAV"], res.get("contribAV"))
    row("**GRR 合计**", res["GRR"], res["pctGRR"], res.get("contribGRR"))
    row(pv_label, res["PV"], res["pctPV"], res.get("contribPV"))
    row("TV 总变差", res["TV"], 100.0, 100.0 if show_contrib else None)
    return lines


def _grr_verdict_lines(res):
    ndc = res["ndc"]
    lines = ["- %%GRR（研究变差）= **%s**" % _pct(res["pctGRR"])]
    if res.get("pctTol") is not None:
        lines.append("- %%公差（6σ/公差）= **%s**（公差 %s）"
                     % (_pct(res["pctTol"]), _fmt(res["tol"])))
    lines.append("- ndc（可区分类别数）= **%s**（要求 ≥5）"
                 % (ndc if ndc is not None else "∞"))
    lines.append("- 判定：**%s**（%%GRR≤10%% 且 ndc≥5 合格；10%%–30%% 有条件接受；"
                 ">30%% 不合格）" % res["verdict"]["label"])
    dom = "EV 重复性" if res["EV"] >= res["AV"] else "AV 再现性"
    lines.append("- 变差主导项：%s（EV %s vs AV %s）"
                 % (dom, _pct(res["pctEV"]), _pct(res["pctAV"])))
    return lines


def render_crossed(res):
    avg, anova = res["avgRange"], res["anova"]
    lines = ["设计：%d 位操作员 × %d 个零件 × 每件 %d 次。" % (avg["ops"], avg["parts"], avg["trials"]), ""]
    if anova:
        lines += ["### ANOVA 法（主结论）", ""]
        lines += _grr_verdict_lines(anova) + [""]
        lines += _grr_eval_table(anova, True) + [""]
        ss, df, ms = anova["ss"], anova["df"], anova["ms"]
        lines += ["含交互 ANOVA 表（操作员/零件 F 以 MS交互 为分母）：", "",
                  "| 来源 | df | SS | MS | F | P |", "|---|---|---|---|---|---|",
                  "| 零件 | %d | %s | %s | %s | %s |" % (df["B"], _fmt(ss["B"]), _fmt(ms["B"]), _fmt(anova["fWith"]["B"]), _p_fmt(anova["pWith"]["B"])),
                  "| 操作员 | %d | %s | %s | %s | %s |" % (df["A"], _fmt(ss["A"]), _fmt(ms["A"]), _fmt(anova["fWith"]["A"]), _p_fmt(anova["pWith"]["A"])),
                  "| 零件×操作员 | %d | %s | %s | %s | %s |" % (df["AB"], _fmt(ss["AB"]), _fmt(ms["AB"]), _fmt(anova["fAB"]), _p_fmt(anova["pAB"], eq=True)),
                  "| 重复性 | %d | %s | %s | | |" % (df["E"], _fmt(ss["E"]), _fmt(ms["E"])), ""]
        if anova["pooled"]:
            lines += ["交互不显著（p%s > α=%g），已并入误差（pooling，与现行 Minitab 默认一致）；"
                      "合并后误差 MS=%s（df=%d），零件 F=%s，操作员 F=%s。"
                      % (_p_fmt(anova["pAB"], eq=True), anova["alphaRemove"], _fmt(ms["Ep"]),
                         df["AB"] + df["E"], _fmt(anova["fWithout"]["B"]),
                         _fmt(anova["fWithout"]["A"])), ""]
        else:
            lines += ["交互显著（p%s ≤ α=%g），保留交互项，AV 含操作员与交互分量。"
                      % (_p_fmt(anova["pAB"], eq=True), anova["alphaRemove"]), ""]
        lines += ["方差分量：GRR %s、重复性 %s、再现性 %s、零件 %s、总 %s。"
                  % (_fmt(anova["varGRR"]), _fmt(anova["varE"]),
                     _fmt(anova["varA"] + anova["varAB"]), _fmt(anova["varB"]),
                     _fmt(anova["varTotal"])), ""]
    else:
        lines += ["> ANOVA 法未计算：%s" % res["anovaError"], ""]
    lines += ["### 均值-极差法（对照）", ""]
    lines += _grr_verdict_lines(avg) + [""]
    lines += _grr_eval_table(avg, False) + [""]
    lines.append("R̄=%s，操作员均值极差 Xdiff=%s，零件均值极差 Rp=%s。"
                 % (_fmt(avg["rBar"]), _fmt(avg["xDiff"]), _fmt(avg["Rp"])))
    return lines


def render_nested(res):
    lines = ["设计：%d 位操作员 × 每人 %d 个不同零件 × 每件 %d 次（破坏性测量）。"
             % (res["ops"], res["partsPerOp"], res["trials"]), ""]
    lines += _grr_verdict_lines(res) + [""]
    lines += _grr_eval_table(res, True, "PV 零件间变差") + [""]
    ss, df, ms = res["ss"], res["df"], res["ms"]
    lines += ["嵌套 ANOVA 表（操作员 F 以 MS零件(操作员) 为分母）：", "",
              "| 来源 | df | SS | MS | F | P |", "|---|---|---|---|---|---|",
              "| 操作员 | %d | %s | %s | %s | %s |" % (df["A"], _fmt(ss["A"]), _fmt(ms["A"]), _fmt(res["f"]["A"]), _p_fmt(res["p"]["A"])),
              "| 零件(操作员) | %d | %s | %s | %s | %s |" % (df["P"], _fmt(ss["P"]), _fmt(ms["P"]), _fmt(res["f"]["P"]), _p_fmt(res["p"]["P"])),
              "| 重复性 | %d | %s | %s | | |" % (df["E"], _fmt(ss["E"]), _fmt(ms["E"])),
              "| 总计 | %d | %s | | | |" % (df["T"], _fmt(ss["T"])), ""]
    lines.append("方差分量：GRR %s、重复性 %s、再现性(操作员) %s、零件间 %s、总 %s。"
                 % (_fmt(res["varGRR"]), _fmt(res["varE"]), _fmt(res["varOp"]),
                    _fmt(res["varPart"]), _fmt(res["varTotal"])))
    if res["opTruncated"] or res["partTruncated"]:
        lines.append("注：负方差分量已截断为 0（与 Minitab 一致）。")
    lines += ["",
              "> 嵌套口径局限：操作员分量可能混入各人所测零件批次本身的差异"
              "（零件须从同一过程随机抽取、随机分配）；同一零件多次测量若来自同批不同试样，"
              "重复性含试样间变差、不可分离。"]
    return lines


def render_bias(res):
    lines = ["- 测量次数 n=%d，参考值 %s" % (res["n"], _fmt(res["ref"])),
             "- 测量均值 %s，样本标准差 %s" % (_fmt(res["mean"]), _fmt(res["sd"])),
             "- 平均偏倚 = **%s**（均值 − 参考值）" % _fmt(res["bias"])]
    if res["pctTol"] is not None:
        lines.append("- %%偏倚（占公差）= **%s**" % _pct(res["pctTol"]))
    lines += ["- t=%s，p%s（%s）" % (_fmt(res["t"]), _p_fmt(res["p"], eq=True),
                                       "偏倚显著不为零" if res["p"] < 0.05 else "偏倚不显著"),
              "- 判定：**%s**" % res["verdict"]["label"], "",
              "> 口径说明：本工具用样本标准差法 t 检验、%偏倚以公差为分母；"
              "Minitab 默认样本极差法（d2*）、%Bias 以过程变差为分母，数值会略有不同。"]
    return lines


def render_linearity(res):
    lines = ["- 偏倚回归方程：偏倚 = %s %s %s × 参考值"
             % (_fmt(res["intercept"]), "+" if res["slope"] >= 0 else "−",
                _fmt(abs(res["slope"]))),
             "- R²=%s；斜率 t=%s，p%s；截距 t=%s，p%s"
             % (_fmt(res["r2"]), _fmt(res["t"]), _p_fmt(res["p"], eq=True),
                _fmt(res["tIntercept"]), _p_fmt(res["pIntercept"], eq=True)),
             "- %%线性 = **%s**（|斜率|×100，与 Minitab %%Linearity 同口径）"
             % _pct(res["pctLinearity"]),
             "- 判定：**%s**（≤5%% 合格；5%%–10%% 有条件接受；>10%% 不合格）"
             % res["verdict"]["label"], "",
             "| 参考值 | n | 测量均值 | 平均偏倚 |", "|---|---|---|---|"]
    for b in res["byRef"]:
        lines.append("| %s | %d | %s | %s |" % (_fmt(b["ref"]), b["n"],
                                                _fmt(b["mean"]), _fmt(b["bias"])))
    return lines


def render_stability(res):
    lines = ["- 子组数 %d，每组 n=%d；X̿=%s，R̄=%s"
             % (len(res["subs"]), res["n"], _fmt(res["xbb"]), _fmt(res["rBar"])),
             "- Xbar 控制限：UCL=%s，LCL=%s" % (_fmt(res["uclX"]), _fmt(res["lclX"])),
             "- R 控制限：UCL=%s，LCL=%s" % (_fmt(res["uclR"]), _fmt(res["lclR"]))]
    if res["truncated"]:
        lines.append("- 注：子组大小不一致，已按最小子组大小 n=%d 截取。" % res["n"])
    if res["ooc"]:
        lines.append("- 失控子组：**%s**" % "、".join(res["ooc"]))
    else:
        lines.append("- 无失控子组。")
    lines.append("- 判定：**%s**（仅判点出界一条准则）" % res["verdict"]["label"])
    lines += ["", "| 子组 | Xbar | R | 状态 |", "|---|---|---|---|"]
    for s in res["subs"]:
        state = "失控" if (s["oocX"] or s["oocR"]) else "正常"
        lines.append("| %s | %s | %s | %s |" % (s["name"], _fmt(s["xbar"]),
                                                _fmt(s["range"]), state))
    return lines


def render_attribute(res):
    o = res["overall"]
    lines = ["- 有效性（逐次判定与标准一致率）= **%s**（要求 ≥90%%）" % _pct(o["effectiveness"]),
             "- 漏判率（不良判为合格）= **%s**（要求 ≤2%%）" % _pct(o["miss"]),
             "- 误判率（良品判为不合格）= **%s**（要求 ≤5%%）" % _pct(o["falseAlarm"]),
             "- Cohen Kappa（判定-标准）= %s；Fleiss Kappa（全体与标准，Minitab 口径）= %s"
             % (_fmt(o["kappa"]), _fmt(o["fleissAllVsStd"])),
             "- Between Appraisers 一致率 = %s；All Appraisers vs Standard = %s（以零件为分母）"
             % (_pct(o["between"]), _pct(o["allVsStd"])),
             "- 判定：**%s**" % res["verdict"]["label"], "",
             "| 检验员 | 判定次数 | 有效性 | 漏判率 | 误判率 | 检验员内一致 | 与标准一致 | Cohen Kappa |",
             "|---|---|---|---|---|---|---|---|"]
    for p in res["per"]:
        lines.append("| %s | %d | %s | %s | %s | %s | %s | %s |" % (
            p["name"], p["total"], _pct(p["effectiveness"]), _pct(p["miss"]),
            _pct(p["falseAlarm"]), _pct(p["within"]), _pct(p["vsStd"]),
            _fmt(p["kappa"])))
    return lines


RENDERERS = {"grrCrossed": render_crossed, "grrNested": render_nested,
             "bias": render_bias, "linear": render_linearity,
             "stability": render_stability, "attribute": render_attribute}


def render_markdown(analyses, warnings, source):
    lines = ["# MSA 测量系统分析报告", "",
             "数据文件：`%s`；计算依据 AIAG《测量系统分析》参考手册第四版。" % source, ""]
    if warnings:
        lines += ["## 数据提示", ""] + ["- " + w for w in warnings] + [""]
    for a in analyses:
        lines += ["## %s" % a["title"], ""]
        if "error" in a:
            lines += ["> ⚠️ 无法计算：%s" % a["error"], ""]
        else:
            lines += RENDERERS[a["type"]](a["result"]) + [""]
    return "\n".join(lines).rstrip() + "\n"


def _jsonable(obj):
    if isinstance(obj, float) and not math.isfinite(obj):
        return None
    if isinstance(obj, dict):
        return {k: _jsonable(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [_jsonable(v) for v in obj]
    return obj


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="msa.py",
        description="MSA 测量系统分析（AIAG 第四版）：GR&R 交叉/嵌套、偏倚、线性、稳定性、属性一致性")
    parser.add_argument("--version", action="version", version="msa.py " + __version__)
    sub = parser.add_subparsers(dest="cmd", required=True)
    helps = {"auto": "自动识别模板各表或长表结构并跑对应分析",
             "grr-crossed": "交叉型 GR&R（均值-极差法 + ANOVA 法）",
             "grr-nested": "嵌套型 GR&R（破坏性测量）",
             "bias": "偏倚分析", "linearity": "线性分析",
             "stability": "稳定性分析（Xbar-R）", "attribute": "属性一致性分析"}
    for name, h in helps.items():
        p = sub.add_parser(name, help=h)
        p.add_argument("file", help="数据文件 .xlsx / .csv")
        p.add_argument("--usl", type=float, default=None, help="公差上限")
        p.add_argument("--lsl", type=float, default=None, help="公差下限")
        p.add_argument("--reference", type=float, default=None,
                       help="偏倚分析的参考值（标准件真值）")
        p.add_argument("--alpha-remove", type=float, default=0.05,
                       help="交叉 ANOVA 去掉交互项的 α（默认 0.05，对齐现行 Minitab）")
        p.add_argument("--json", action="store_true", help="输出 JSON 结构化结果")
    args = parser.parse_args(argv)
    try:
        analyses, warnings = run_command(args.cmd, args.file, args)
    except MSAError as e:
        if args.json:
            print(json.dumps({"error": str(e)}, ensure_ascii=False, indent=2))
        else:
            print("错误：%s" % e, file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(_jsonable({"source": args.file, "warnings": warnings,
                                     "analyses": analyses}),
                         ensure_ascii=False, indent=2))
    else:
        sys.stdout.write(render_markdown(analyses, warnings, args.file))
    # 显式子命令计算失败 → 非零退出；auto 只要有一项成功即 0
    if args.cmd == "auto":
        return 0 if any("result" in a for a in analyses) else 2
    return 0 if analyses and "result" in analyses[0] else 2


if __name__ == "__main__":
    sys.exit(main())
