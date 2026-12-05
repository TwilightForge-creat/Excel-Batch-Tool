# -*- coding: utf-8 -*-
"""pytest 公共配置：确保工作区根目录在 sys.path 中，便于 `import processor`。"""

import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))
