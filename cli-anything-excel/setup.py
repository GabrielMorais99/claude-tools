#!/usr/bin/env python3
"""setup.py for cli-anything-excel (install with: pip install .)."""

from setuptools import find_namespace_packages, setup

with open("cli_anything/excel/README.md", "r", encoding="utf-8") as fh:
    long_description = fh.read()

setup(
    name="cli-anything-excel",
    version="1.0.0",
    author="cli-anything contributors",
    description="CLI harness for Microsoft Excel - create, edit, calculate and export workbooks via Excel COM automation",
    long_description=long_description,
    long_description_content_type="text/markdown",
    url="https://github.com/HKUDS/CLI-Anything",
    packages=find_namespace_packages(include=["cli_anything.*"]),
    classifiers=[
        "Development Status :: 4 - Beta",
        "Intended Audience :: Developers",
        "Topic :: Office/Business :: Financial :: Spreadsheet",
        "License :: OSI Approved :: MIT License",
        "Operating System :: Microsoft :: Windows",
        "Programming Language :: Python :: 3",
        "Programming Language :: Python :: 3.10",
        "Programming Language :: Python :: 3.13",
    ],
    python_requires=">=3.10",
    install_requires=[
        "click>=8.0.0",
        "prompt-toolkit>=3.0.0",
        "pywin32>=306; sys_platform == 'win32'",
    ],
    extras_require={
        "dev": ["pytest>=7.0.0", "openpyxl>=3.1.0"],
    },
    entry_points={
        "console_scripts": [
            "cli-anything-excel=cli_anything.excel.excel_cli:main",
        ],
    },
    package_data={
        "cli_anything.excel": ["skills/*.md", "README.md"],
    },
    include_package_data=True,
    zip_safe=False,
)
