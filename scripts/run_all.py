"""一键跑完整条流水线（6 步）：造虚构样本 → 算三个率 → 生成 xlsx → 读回自检 → CSV 预览 → 刷新 MANIFEST 并核对。

任一步非 0 退出即中止，并把该步退出码原样返回；每步的输出写进 docs/checks/ 下的日志。
第 6 步会刷新 MANIFEST.sha256 并逐文件核对，所以「先跑一遍流水线、再校验清单」永远是自洽的。
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
LOGS = ROOT / "docs" / "checks"

STEPS = [
    ("造虚构抽样样本（180 条）", "scripts/make_sample_data.py", "01-sample-data.log"),
    ("算空值率 / 格式错误率 / 重复率", "scripts/sample_quality.py", "02-sample-quality.log"),
    ("生成 xlsx 盘点表", "scripts/generate_field_inventory.py", "03-generate-workbook.log"),
    ("读回 xlsx 自检", "scripts/validate_field_inventory.py", "04-validate-workbook.log"),
    ("导出关键工作表 CSV 预览", "scripts/export_preview.py", "05-export-preview.log"),
]


def run(script: str):
    proc = subprocess.run([sys.executable, str(ROOT / script)], cwd=str(ROOT),
                          capture_output=True, text=True, encoding="utf-8", errors="replace")
    output = (proc.stdout or "") + (proc.stderr or "")
    print(output, end="" if output.endswith("\n") else "\n")
    return proc.returncode, output


def write_log(name: str, index: int, total: int, title: str, commands: list[str], code: int, output: str) -> None:
    LOGS.mkdir(parents=True, exist_ok=True)
    head = ["步骤：%d/%d  %s" % (index, total, title)]
    head += ["命令：%s" % c for c in commands]
    head += ["退出码：%d" % code, ""]
    text = "\n".join(head) + output.rstrip("\n") + "\n"
    (LOGS / name).write_text(text, encoding="utf-8", newline="\n")


def main() -> int:
    total = len(STEPS) + 1
    transcript: list[str] = []
    for i, (title, script, log_name) in enumerate(STEPS, start=1):
        header = "步骤 %d/%d  %s" % (i, total, title)
        print("=" * 72)
        print(header)
        print("=" * 72)
        transcript += ["=" * 72, header, "=" * 72]
        code, output = run(script)
        transcript.append(output.rstrip("\n"))
        write_log(log_name, i, total, title, ["python " + script], code, output)
        if code != 0:
            print("步骤 %d 失败：%s exit=%d" % (i, script, code))
            write_log("06-run-all.log", i, total, "流水线中止", ["python scripts/run_all.py"], code, "\n".join(transcript))
            return code
        print("OK %s exit=0" % script)
        transcript += [output.rstrip("\n"), "OK %s exit=0" % script]

    # 第 6 步：先落日志骨架（这样清单能把它一起登记），再刷新清单、核对。
    title = "刷新 MANIFEST.sha256 并逐文件核对"
    print("=" * 72)
    print("步骤 %d/%d  %s" % (total, total, title))
    print("=" * 72)
    write_log("07-manifest.log", total, total, title, ["python scripts/make_manifest.py"], 0, "")
    code, m_out = run("scripts/make_manifest.py")
    if code != 0:
        return code
    write_log("07-manifest.log", total, total, title, ["python scripts/make_manifest.py"], code, m_out)
    code, m_out = run("scripts/make_manifest.py")  # 07 日志已写入，再刷一次让它进入清单
    if code != 0:
        return code
    code, v_out = run("scripts/verify_manifest.py")
    if code != 0:
        return code

    transcript += ["=" * 72, "步骤 %d/%d  %s" % (total, total, title), "=" * 72,
                   m_out.rstrip("\n"), v_out.rstrip("\n")]
    final = "全部 %d 步通过；MANIFEST.sha256 已刷新并逐文件核对" % total
    transcript.append(final)
    write_log("06-run-all.log", total, total, "完整流水线", ["python scripts/run_all.py"], 0, "\n".join(transcript))
    # 06 日志刚写入，再刷一次清单并复核，保证提交后的树与清单严格一致。
    code, _ = run("scripts/make_manifest.py")
    if code != 0:
        return code
    code, v_out2 = run("scripts/verify_manifest.py")
    if code != 0:
        return code
    print("")
    print(final)
    print(v_out2.strip())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())