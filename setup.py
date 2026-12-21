"""Setup for cli-agnet (namespace package: cli_anything.office)."""

from setuptools import find_namespace_packages, setup

setup(
    name="cli-agnet",
    version="0.1.0",
    description="Agent-native CLI harness for Microsoft Office (Word/Excel/PowerPoint) via Windows COM",
    long_description=open("README.md", encoding="utf-8").read(),
    long_description_content_type="text/markdown",
    author="milecho",
    url="https://github.com/milecho/cli-agnet",
    license="MIT",
    packages=find_namespace_packages(include=["cli_anything*"]),
    install_requires=[
        "click>=8.0",
        "pywin32>=305; sys_platform == 'win32'",
    ],
    extras_require={
        "test": ["pytest>=7.0"],
    },
    entry_points={
        "console_scripts": [
            "cli-agnet=cli_anything.office.office_cli:main",
        ],
    },
    python_requires=">=3.9",
    classifiers=[
        "Development Status :: 3 - Alpha",
        "Environment :: Console",
        "Operating System :: Microsoft :: Windows",
        "Programming Language :: Python :: 3",
        "Topic :: Office/Business",
    ],
)
