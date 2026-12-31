#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""msa.py 自测：python3 tests/test_msa.py（或 pytest）。

基准 1：AIAG MSA 第四版手册 GR&R 例（与 Minitab 官方 GageData 示例同源，
10 零件 × 3 操作员 × 3 重复，公差 8）。Minitab 官方输出：
ANOVA %StudyVar=27.86、%Tolerance=22.68、ndc=4、
方差分量 GRR 0.09143 / 重复性 0.03997 / 再现性 0.05146 / 零件 1.08645；
均值-极差法 %GRR=26.68、ndc=5。
基准 2：模板示例嵌套数据 %GRR=27.9、ndc=4；属性示例有效性 95.0%。
"""
import csv
import json
import os
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "scripts"))
import msa  # noqa: E402

# 每零件一行：A 三次、B 三次、C 三次（AIAG 手册例原始 90 个测量值）
GAGEDATA = [
    [0.29, 0.41, 0.64, 0.08, 0.25, 0.07, 0.04, -0.11, -0.15],
    [-0.56, -0.68, -0.58, -0.47, -1.22, -0.68, -1.38, -1.13, -0.96],
    [1.34, 1.17, 1.27, 1.19, 0.94, 1.34, 0.88, 1.09, 0.67],
    [0.47, 0.50, 0.64, 0.01, 1.03, 0.20, 0.14, 0.20, 0.11],
    [-0.80, -0.92, -0.84, -0.56, -1.20, -1.28, -1.46, -1.07, -1.45],
    [0.02, -0.11, -0.21, -0.20, 0.22, 0.06, -0.29, -0.67, -0.49],
    [0.59, 0.75, 0.66, 0.47, 0.55, 0.83, 0.02, 0.01, 0.21],
    [-0.31, -0.20, -0.17, -0.63, 0.08, -0.34, -0.46, -0.56, -0.49],
    [2.26, 1.99, 2.01, 1.80, 2.12, 2.19, 1.77, 1.45, 1.87],
    [-1.36, -1.25, -1.31, -1.68, -1.62, -1.50, -1.49, -1.77, -2.16],
]


def gagedata_rows():
    rows = []
    for part_i, vals in enumerate(GAGEDATA, start=1):
        for op_i, op in enumerate("ABC"):
            for trial in range(3):
                rows.append((op, str(part_i), trial + 1, vals[op_i * 3 + trial]))
    return rows


def close(a, b, tol=5e-4):
    return abs(a - b) <= tol


def test_crossed_anova_minitab_benchmark():
    res = msa.analyze_grr_crossed(gagedata_rows(), usl=4, lsl=-4)
    anova = res["anova"]
    assert anova is not None and anova["pooled"]
    assert close(anova["ss"]["B"], 88.3619, 1e-3)
    assert close(anova["ss"]["A"], 3.1673, 1e-3)
    assert close(anova["ss"]["AB"], 0.3590, 1e-3)
    assert close(anova["ss"]["E"], 2.7589, 1e-3)
    assert close(anova["pAB"], 0.974, 1e-3)
    assert close(anova["varGRR"], 0.09143)
    assert close(anova["varE"], 0.03997)
    assert close(anova["varA"] + anova["varAB"], 0.05146)
    assert close(anova["varB"], 1.08645)
    assert close(anova["contribGRR"], 7.76, 0.01)
    assert close(anova["GRR"], 0.30237)
    assert close(anova["pctGRR"], 27.86, 0.01)
    assert close(anova["pctTol"], 22.68, 0.01)
    assert anova["ndc"] == 4


def test_crossed_avg_range_benchmark():
    avg = msa.analyze_grr_crossed(gagedata_rows(), usl=4, lsl=-4)["avgRange"]
    assert close(avg["EV"], 0.2019, 1e-3)
    assert close(avg["AV"], 0.2297, 1e-3)
    assert close(avg["GRR"], 0.3058, 1e-3)
    assert close(avg["pctGRR"], 26.68, 0.01)
    assert avg["ndc"] == 5


# 模板嵌套示例：3 操作员 × 每人 10 零件 × 2 次，顺序 A(零件1-10) B(11-20) C(21-30)
NESTED_VALUES = [
    9.933, 9.939, 9.944, 9.956, 9.957, 9.965, 9.966, 9.98, 9.977, 9.987,
    9.989, 9.995, 9.995, 10.007, 10.008, 10.016, 10.018, 10.032, 10.033, 10.043,
    9.992, 10.002, 10.003, 10.009, 10.01, 10.022, 10.021, 10.029, 10.029, 10.043,
    10.044, 10.054, 10.059, 10.065, 9.954, 9.966, 9.97, 9.978, 9.978, 9.992,
    10.006, 10.02, 10.019, 10.029, 10.034, 10.04, 10.044, 10.056, 9.944, 9.952,
    9.955, 9.969, 9.968, 9.978, 9.982, 9.988, 9.988, 10.0, 10.0, 10.008,
]


def nested_rows():
    rows = []
    for op_i, op in enumerate("ABC"):
        for part_i in range(10):
            for trial in range(2):
                idx = op_i * 20 + part_i * 2 + trial
                rows.append((op, str(op_i * 10 + part_i + 1), trial + 1,
                             NESTED_VALUES[idx]))
    return rows


def test_nested_example():
    res = msa.analyze_grr_nested(nested_rows(), usl=10.1, lsl=9.9)
    assert close(res["pctGRR"], 27.9, 0.05)
    assert close(res["pctTol"], 28.4, 0.05)
    assert res["ndc"] == 4
    assert res["verdict"]["label"] == "有条件接受"


def test_nested_rejects_crossed_design():
    try:
        msa.analyze_grr_nested(gagedata_rows())
    except msa.MSAError as e:
        assert "交叉设计" in str(e)
    else:
        raise AssertionError("嵌套分析应拒绝交叉设计数据")


def attribute_rows():
    # 模板属性示例等价构造：3 检验员 × 20 零件 × 2 次，
    # 标准不合格零件 {3,7,10,14,17}，共 6 次误判 → 有效性 95.0%
    bad_parts = {3, 7, 10, 14, 17}
    errors = {("A", 1, 1), ("A", 14, 2), ("B", 7, 1),
              ("B", 20, 2), ("C", 3, 2), ("C", 13, 1)}
    rows = []
    for ins in "ABC":
        for part in range(1, 21):
            std = part not in bad_parts
            for trial in (1, 2):
                judge = (not std) if (ins, part, trial) in errors else std
                rows.append((ins, str(part), judge, std))
    return rows


def test_attribute_example():
    res = msa.analyze_attribute(attribute_rows())
    o = res["overall"]
    assert close(o["effectiveness"], 95.0, 0.01)
    assert close(o["miss"], 10.0, 0.01)
    assert close(o["falseAlarm"], 3.33, 0.01)
    assert close(o["kappa"], 0.867, 0.001)
    assert close(o["fleissAllVsStd"], 0.771, 0.001)


def test_bias_linearity_stability_smoke():
    bias = msa.analyze_bias([10.012, 10.018, 10.009, 10.021, 10.015], 10.0, 10.1, 9.9)
    assert bias["bias"] > 0 and bias["p"] < 0.05
    lin = msa.analyze_linearity([(5, 5.03), (5, 5.02), (10, 10.0), (10, 9.99),
                                 (15, 14.97), (15, 14.98)])
    assert lin["slope"] < 0 and lin["pctLinearity"] > 0
    stab_rows = [(f"子组{i}", 10.0 + (0.05 if i == 15 else 0) + d)
                 for i in range(1, 21) for d in (-0.01, 0.0, 0.01, 0.005, -0.005)]
    stab = msa.analyze_stability(stab_rows)
    assert stab["ooc"] == ["子组15"]


def test_distribution_pvalues():
    # 已知临界值：t(0.975,10)=2.228 → 双侧 p=0.05；F(0.95;2,78)≈3.11 → p≈0.05
    assert close(msa.t_pvalue(2.228, 10), 0.05, 1e-3)
    assert close(msa.f_pvalue(3.11, 2, 78), 0.05, 2e-3)


def test_cli_csv_and_json():
    here = os.path.dirname(os.path.abspath(__file__))
    script = os.path.join(here, "..", "scripts", "msa.py")
    with tempfile.TemporaryDirectory() as td:
        path = os.path.join(td, "grr.csv")
        with open(path, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["operator", "part", "trial", "measurement"])
            for op, pt, trial, v in gagedata_rows():
                w.writerow([op, pt, trial, v])
        out = subprocess.run([sys.executable, script, "auto", path,
                              "--usl", "4", "--lsl", "-4", "--json"],
                             capture_output=True, text=True)
        assert out.returncode == 0, out.stderr
        data = json.loads(out.stdout)
        anova = data["analyses"][0]["result"]["anova"]
        assert close(anova["pctGRR"], 27.86, 0.01) and anova["ndc"] == 4
        # 显式选错分析 → 非零退出
        bad = subprocess.run([sys.executable, script, "bias", path],
                             capture_output=True, text=True)
        assert bad.returncode != 0


if __name__ == "__main__":
    tests = [(k, v) for k, v in sorted(globals().items())
             if k.startswith("test_") and callable(v)]
    failed = 0
    for name, fn in tests:
        try:
            fn()
            print("PASS", name)
        except Exception as e:  # noqa: BLE001
            failed += 1
            print("FAIL", name, "->", e)
    print("%d/%d passed" % (len(tests) - failed, len(tests)))
    sys.exit(1 if failed else 0)
