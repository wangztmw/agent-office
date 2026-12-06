"""独立的预览图 CLI：

    python3 -m skills.ppt.preview --theme dark-green -o /tmp/cover.png [--role content]
    python3 -m skills.ppt.preview --spec skills_store/ppt/x.skill.json -o /tmp/x.png
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core.util import SkillStore  # noqa: E402
from skills.ppt.api import preview  # noqa: E402


def main(argv=None):
    p = argparse.ArgumentParser(prog="ppt.preview", description="把学到的 PPT 版式画成 PNG 缩略图")
    g = p.add_mutually_exclusive_group(required=True)
    g.add_argument("--theme", help="skills_store/ppt 下的技能名")
    g.add_argument("--spec", help="spec json 路径")
    p.add_argument("-o", "--out", required=True)
    p.add_argument("--role", default="cover",
                   choices=["cover", "section", "content", "data", "quote", "end"])
    p.add_argument("--scale", type=float, default=90.0, help="每英寸像素数")
    args = p.parse_args(argv)

    if args.spec:
        import json
        spec = json.loads(Path(args.spec).read_text(encoding="utf-8"))
    else:
        spec = SkillStore().load("ppt", args.theme)
    path = preview(spec, args.out, role=args.role, scale=args.scale)
    print(f"✓ {path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
