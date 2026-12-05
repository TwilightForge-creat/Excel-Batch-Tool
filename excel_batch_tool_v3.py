# -*- coding: utf-8 -*-
"""兼容入口：保持 `python excel_batch_tool_v3.py` 的原有运行方式。

真正的实现在 processor.py（纯逻辑）、app.py（GUI）、main.py（入口）。
"""

from main import main

if __name__ == "__main__":
    main()
