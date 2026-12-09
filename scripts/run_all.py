"""一键跑完整条流水线：造虚构样本 → 算三个率 → 生成 xlsx → 读回自检。

任一步非 0 退出即中止，并把该步退出码原样返回，便于 CI / 复核脚本读取。
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
STEPS = [
    ("造虚构抽样样本（180 条）", "scripts/make_sample_data.py"),
    ("算空值率 / 格式错误率 / 重复率", "scripts/sample_quality.py"),
    ("生成 xlsx 盘点表", "scripts/generate_field_inventory.py"),
    ("读回 xlsx 自检", "scripts/validate_field_inventory.py"),
    ("导出关键工作表 CSV 预览", "scripts/export_preview.py"),
]


def main() -> int:
    for i, (title, script) in enumerate(STEPS, start=1):
        print("=" * 72)
        print("步骤 %d/%d  %s" % (i, len(STEPS), title))
        print("=" * 72)
        code = subprocess.call([sys.executable, str(ROOT / script)], cwd=str(ROOT))
        print()
        if code != 0:
            print("步骤 %d 失败：%s exit=%d" % (i, script, code))
            return code
        print("OK %s exit=0" % script)
    print("全部 %d 步通过，耗时步骤见上" % len(STEPS))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
