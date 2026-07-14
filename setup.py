#!/usr/bin/env python3
from setuptools import setup

setup(
    name="excel-to-outline",
    version="1.0.0",
    description="Excel/CSV 转 Word 大纲 — 表格数据到层级大纲文档的转换工具",
    author="",
    author_email="",
    py_modules=["excel_to_outline"],
    python_requires=">=3.8",
    install_requires=[
        "openpyxl>=3.0.0",
        "python-docx>=1.0.0",
    ],
    entry_points={
        "console_scripts": [
            "excel-to-outline=excel_to_outline:main",
        ],
    },
    classifiers=[
        "Programming Language :: Python :: 3",
        "Operating System :: OS Independent",
        "Topic :: Office/Business :: Office Suites",
    ],
)
