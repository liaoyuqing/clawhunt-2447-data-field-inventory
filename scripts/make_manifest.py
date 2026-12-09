"""生成 MANIFEST.sha256：仓库内全部交付文件的逐字节清单。

格式为「<sha256>  <相对路径>」（两个空格），可用 `sha256sum -c MANIFEST.sha256` 或
`python scripts/verify_manifest.py` 复核。清单自身不参与登记，避免自指。
"""
from __future__ import annotations

import hashlib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "MANIFEST.sha256"
SKIP_DIRS = {".git", "__pycache__", ".pytest_cache", ".mypy_cache"}


def deliverable_paths() -> list[Path]:
    """返回需要登记的文件（相对路径），排除清单自身、缓存目录与 .pyc。"""
    out = []
    for path in ROOT.rglob("*"):
        if not path.is_file():
            continue
        rel = path.relative_to(ROOT)
        if any(part in SKIP_DIRS for part in rel.parts):
            continue
        if rel.name == MANIFEST.name or rel.suffix == ".pyc":
            continue
        out.append(rel)
    return sorted(out, key=lambda p: p.as_posix())


def sha256_of(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def manifest_lines() -> list[str]:
    return ["%s  %s" % (sha256_of(ROOT / rel), rel.as_posix()) for rel in deliverable_paths()]


def main() -> int:
    lines = manifest_lines()
    MANIFEST.write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")
    print("已刷新 %s：登记 %d 个文件（清单自身不参与）" % (MANIFEST.name, len(lines)))
    print("格式：<sha256>  <相对路径>；核对：python scripts/verify_manifest.py")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())