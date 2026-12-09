"""按 MANIFEST.sha256 逐文件核对：缺文件、多文件、哈希不符都会报错并退出 1。"""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import make_manifest  # noqa: E402

MANIFEST = ROOT / "MANIFEST.sha256"


def main() -> int:
    if not MANIFEST.exists():
        print("缺少 %s，先跑 python scripts/make_manifest.py" % MANIFEST.name)
        return 1
    listed = {}
    for lineno, raw in enumerate(MANIFEST.read_text(encoding="utf-8").splitlines(), start=1):
        if not raw.strip():
            continue
        digest, sep, rel = raw.partition("  ")
        if not sep or len(digest) != 64:
            print("MANIFEST 第 %d 行格式错误：%s" % (lineno, raw))
            return 1
        listed[rel] = digest
    actual = {p.as_posix(): p for p in make_manifest.deliverable_paths()}

    missing = sorted(set(listed) - set(actual))
    extra = sorted(set(actual) - set(listed))
    bad = []
    for rel, digest in listed.items():
        if rel in actual and make_manifest.sha256_of(actual[rel]) != digest:
            bad.append(rel)

    print("MANIFEST 登记 %d 个文件，磁盘上 %d 个文件" % (len(listed), len(actual)))
    for rel in missing:
        print("缺失（清单有、磁盘无）：%s" % rel)
    for rel in extra:
        print("多出（磁盘有、清单无）：%s" % rel)
    for rel in sorted(bad):
        print("哈希不符：%s" % rel)
    if missing or extra or bad:
        print("核对失败：缺失 %d，多出 %d，哈希不符 %d" % (len(missing), len(extra), len(bad)))
        return 1
    print("通过：%d 个文件逐字节一致（清单自身不参与）" % len(listed))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())