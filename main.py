# -*- coding: utf-8 -*-
"""程序入口：配置日志与主题，启动 GUI。"""

import logging

import customtkinter as ctk

from app import ExcelBatchApp

LOG_FORMAT = "%(asctime)s %(levelname)s %(name)s: %(message)s"


def main() -> None:
    """启动应用。"""
    logging.basicConfig(level=logging.INFO, format=LOG_FORMAT)
    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")
    root = ctk.CTk()
    ExcelBatchApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
