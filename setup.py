#!/usr/bin/env python3
"""
Setup script for Menu Parser tool.
"""

from setuptools import setup, find_packages

with open("README.md", "r", encoding="utf-8") as fh:
    long_description = fh.read()

with open("requirements.txt", "r", encoding="utf-8") as fh:
    requirements = [line.strip() for line in fh if line.strip() and not line.startswith("#")]

setup(
    name="menu-parser",
    version="1.0.0",
    author="Menu Parser Team",
    author_email="contact@menuparser.com",
    description="A command-line tool for converting unstructured menu documents into structured meal plans with nutrition enrichment",
    long_description=long_description,
    long_description_content_type="text/markdown",
    url="https://github.com/menu-parser/menu-parser",
    packages=find_packages(),
    classifiers=[
        "Development Status :: 4 - Beta",
        "Intended Audience :: Developers",
        "Intended Audience :: Healthcare Industry",
        "License :: OSI Approved :: MIT License",
        "Operating System :: OS Independent",
        "Programming Language :: Python :: 3",
        "Programming Language :: Python :: 3.8",
        "Programming Language :: Python :: 3.9",
        "Programming Language :: Python :: 3.10",
        "Programming Language :: Python :: 3.11",
        "Topic :: Text Processing :: Linguistic",
        "Topic :: Scientific/Engineering :: Artificial Intelligence",
    ],
    python_requires=">=3.8",
    install_requires=requirements,
    entry_points={
        "console_scripts": [
            "menu-parser=menu_parser:main",
        ],
    },
    include_package_data=True,
    package_data={
        "": ["*.txt", "*.csv", "*.json"],
    },
) 