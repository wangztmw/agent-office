"""测试隔离：把技能库指向临时目录，避免污染真实 skills_store/。

所有 test_*.py 在插入 sys.path 之后 `import _bootstrap` 即可。
"""
import os
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if not os.environ.get("OFFICE_STORE"):
    os.environ["OFFICE_STORE"] = tempfile.mkdtemp(prefix="office-store-")
