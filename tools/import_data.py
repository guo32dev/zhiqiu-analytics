# -*- coding: utf-8 -*-
"""命令行入口：python tools\import_data.py --src <数据文件夹> [--check]

实际逻辑在 analyst_agent\importer.py（app.py 启动时扫描「我的表格」也会调用同一套）。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from analyst_agent.importer import main  # noqa: E402

if __name__ == "__main__":
    main()