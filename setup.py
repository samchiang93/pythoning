from setuptools import setup, find_packages

with open("README.md", "r", encoding="utf-8") as fh:
    long_description = fh.read()

with open("requirements.txt", "r", encoding="utf-8") as fh:
    requirements = [line.strip() for line in fh if line.strip() and not line.startswith("#")]

setup(
    name="gongwengeshi",
    version="0.1.0",
    author="Claude",
    author_email="author@example.com",
    description="公文格式排版工具，符合GB/T 9704-2012国家标准",
    long_description=long_description,
    long_description_content_type="text/markdown",
    url="https://github.com/yourusername/gongwengeshi",
    packages=find_packages(),
    classifiers=[
        "Programming Language :: Python :: 3",
        "Programming Language :: Python :: 3.8",
        "Programming Language :: Python :: 3.9",
        "Programming Language :: Python :: 3.10",
        "Programming Language :: Python :: 3.11",
        "License :: OSI Approved :: MIT License",
        "Operating System :: OS Independent",
    ],
    python_requires=">=3.8",
    install_requires=requirements,
    entry_points={
        "console_scripts": [
            "gongwen=gongwen.cli:main",
        ],
    },
)
