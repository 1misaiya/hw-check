# -*- coding: utf-8 -*-
"""预算生成器「显卡偏好」自动化测试。

运行：py -m unittest test_gpu_preference -v
只依赖 Python 标准库；会加载同目录 plus.py 与 prices.json。
"""
import glob
import importlib.util
import os
import re
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))


def load(path, name):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


m = load(os.path.join(HERE, "plus.py"), "plus_under_test")

USAGES = ["办公/家用", "网游/竞技", "主流3A游戏", "2K高刷游戏", "视频剪辑/生产力", "AI入门/本地模型"]


def first(report, prefix):
    for line in report.splitlines():
        if line.startswith(prefix):
            return line
    return None


def total_of(report):
    hit = re.search(r"整机参考总价：￥(\d+)", report)
    return int(hit.group(1)) if hit else None


class TestVendorClassification(unittest.TestCase):
    """阵营必须按芯片判定，不能按板卡品牌判定。"""

    def test_chip_rules(self):
        cases = [
            ({"name": "RTX 4060", "price": 2100}, "NVIDIA"),
            ({"name": "GTX 1650", "price": 900}, "NVIDIA"),
            ({"name": "RX 7800XT", "price": 3700}, "AMD"),
            ({"name": "Intel Arc B580 12G", "price": 2000}, "Intel"),
            ({"name": "核显（无独显）", "price": 0}, "核显"),
        ]
        for gpu, expect in cases:
            self.assertEqual(m.gpu_vendor(gpu), expect)

    def test_brand_does_not_decide_vendor(self):
        # 盈通同时出 N 卡和 A 卡；同一个板卡品牌要按 chip 分成两个阵营。
        n = {"name": "盈通 RTX 5070 12G 樱瞳", "chip": "RTX 5070 12G", "brand": "盈通", "price": 5000}
        a = {"name": "盈通 RX 9070 16G 樱瞳", "chip": "RX 9070 16G", "brand": "盈通", "price": 4500}
        self.assertEqual(m.gpu_vendor(n), "NVIDIA")
        self.assertEqual(m.gpu_vendor(a), "AMD")
        self.assertEqual(n["brand"], a["brand"])

    def test_every_budget_gpu_has_known_vendor(self):
        for gpu in m.SIM_GPUS:
            self.assertIn(m.gpu_vendor(gpu), ("核显", "NVIDIA", "AMD", "Intel"), gpu["name"])

    def test_preference_map(self):
        self.assertEqual(m.preference_vendor("优先N卡"), "NVIDIA")
        self.assertEqual(m.preference_vendor("优先A卡"), "AMD")
        self.assertEqual(m.preference_vendor("优先I卡"), "Intel")
        self.assertIsNone(m.preference_vendor("不限（均衡）"))
        self.assertIsNone(m.preference_vendor("优先核显"))


class TestPreferenceBehaviour(unittest.TestCase):
    def test_default_equals_explicit_balanced(self):
        """默认不传偏好 == 显式「不限（均衡）」，即偏好功能不改变原有默认行为。"""
        def strip_time(report):
            return "\n".join(l for l in report.splitlines() if not l.startswith("生成时间："))

        for usage in USAGES:
            for budget in (3000, 5000, 8000, 12000, 25000):
                default = m.generate_budget_build(budget, usage)
                balanced = m.generate_budget_build(budget, usage, "不限（均衡）")
                self.assertEqual(strip_time(default), strip_time(balanced), "%s / %s" % (usage, budget))
                self.assertNotIn("已回退", default)
                self.assertIn("显卡偏好：不限（均衡）", default)

    def test_preference_header_present(self):
        for pref in m.GPU_PREFERENCE_CHOICES:
            r = m.generate_budget_build(8000, "主流3A游戏", pref)
            self.assertIn("显卡偏好：" + pref, r)
            self.assertIn("实际采用显卡芯片阵营：", r)

    def test_nvidia_amd_intel_8000(self):
        expect = {"优先N卡": "NVIDIA", "优先A卡": "AMD", "优先I卡": "Intel"}
        for pref, vendor in expect.items():
            r = m.generate_budget_build(8000, "主流3A游戏", pref)
            self.assertIn("实际采用显卡芯片阵营：" + vendor, r, pref)
            self.assertNotIn("已回退", r, pref)
            gpu_line = first(r, "显卡：")
            self.assertIsNotNone(gpu_line)
            self.assertIn("参考价：￥", gpu_line)

    def test_igpu_preference(self):
        for usage in USAGES:
            for budget in (3000, 8000, 25000):
                r = m.generate_budget_build(budget, usage, "优先核显")
                if "没有生成出符合" in r:
                    # 无解时必须说明原因 + 给最低预算建议，且绝不偷偷配独显
                    self.assertIn("原因：", r, "%s/%s" % (usage, budget))
                    self.assertIn("最低预算建议", r)
                    self.assertIn("不能回退到独立显卡", r)
                    self.assertIsNone(first(r, "显卡："))
                else:
                    self.assertIn("实际采用显卡芯片阵营：核显", r, "%s/%s" % (usage, budget))
                    self.assertIn("显卡：核显（无独显）", r)
                    self.assertIn("带核显", first(r, "CPU："))
                    self.assertIn("参考价：￥0", first(r, "显卡："))
                    self.assertNotIn("已回退到", r)

    def test_price_sum_equals_total(self):
        for pref in m.GPU_PREFERENCE_CHOICES:
            for budget in (3000, 5000, 12000, 40000):
                r = m.generate_budget_build(budget, "2K高刷游戏", pref)
                line = first(r, "总价核对：")
                if line is None:
                    # 该组合确实无可行方案：应给出说明而不是崩溃或空报告
                    self.assertTrue(("没有生成出符合" in r) or ("当前价格表下没有满足" in r))
                    continue
                nums = [int(x) for x in re.findall(r"\d+", line.split("=")[0])]
                self.assertEqual(sum(nums), total_of(r))
                self.assertEqual(int(line.split("=")[1].strip()), total_of(r))
                self.assertTrue(("剩余 ￥" in r) or ("超支 ￥" in r) or ("该预算下最低可行方案" in r))

    def test_fallback_is_not_silent(self):
        # 找一个确实触发回退的组合：低预算 + 办公/家用（原逻辑强制核显）+ 优先N卡
        r = m.generate_budget_build(3000, "办公/家用", "优先N卡")
        self.assertIn("未找到符合偏好的方案，已回退到：不限（均衡）", r)
        self.assertIn("【注意】", r)

    def test_invalid_preference(self):
        r = m.generate_budget_build(8000, "主流3A游戏", "优先外星卡")
        self.assertIn("未知显卡偏好", r)

    def test_no_crash_across_matrix(self):
        for usage in USAGES:
            for budget in (1500, 3000, 5000, 8000, 12000, 25000, 40000):
                for pref in m.GPU_PREFERENCE_CHOICES:
                    r = m.generate_budget_build(budget, usage, pref)
                    self.assertIsInstance(r, str)
                    self.assertGreater(len(r), 50)


if __name__ == "__main__":
    unittest.main(verbosity=2)
