#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
软著材料自动生成工具（完整版）
功能：
1 统计代码
2 抽取源码
3 自动裁剪60页
4 生成软件说明书
5 生成项目结构
6 打包软著材料
"""

import os
import zipfile
from pathlib import Path
from docx import Document
from docx.shared import Pt

# ===== 配置 =====

LINES_PER_PAGE = 50
MAX_PAGES = 60

EXCLUDE_DIRS = {
    ".git", ".idea", "node_modules", "dist", "build",
    "bin", "obj", "__pycache__", "venv", ".venv"
}

CODE_EXT = {
    ".py", ".js", ".ts", ".vue",
    ".java", ".kt",
    ".cs", ".xaml",
    ".xml", ".html", ".css"
}

OUTPUT_DIR = "软著材料"

# =====================


def count_lines(file):

    try:
        with open(file, "rb") as f:
            return sum(1 for _ in f)
    except:
        return 0


def clean_blank_lines(lines):

    result = []
    last_blank = False

    for line in lines:

        if line.strip() == "":
            # if not last_blank:
            #     result.append("\n")
            last_blank = True
        else:
            result.append(line)
            last_blank = False

    return result


def scan_code(project):

    files = []
    total_lines = 0

    for root, dirs, filenames in os.walk(project):

        dirs[:] = [d for d in dirs if d not in EXCLUDE_DIRS]

        for name in filenames:

            ext = Path(name).suffix.lower()

            if ext not in CODE_EXT:
                continue

            file_path = Path(root) / name

            lines = count_lines(file_path)

            if lines == 0:
                continue

            files.append((file_path, lines))
            total_lines += lines

    return files, total_lines


def generate_structure(project):

    structure = []

    for root, dirs, files in os.walk(project):

        dirs[:] = [d for d in dirs if d not in EXCLUDE_DIRS]

        level = root.replace(str(project), "").count(os.sep)

        indent = "  " * level

        structure.append(f"{indent}{Path(root).name}/")

        subindent = "  " * (level + 1)

        for f in files:
            structure.append(f"{subindent}{f}")

    #return "\n".join(structure)
    return "".join(structure)


def generate_source_doc(project, files, output):

    doc = Document()

    doc.add_heading("软件源代码", level=1)

    all_lines = []

    for file_path, _ in files:

        try:

            with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
                code = f.readlines()

            code = clean_blank_lines(code)

            all_lines.append(f"// FILE: {file_path.relative_to(project)}")
            #all_lines.append(f"\n// FILE: {file_path.relative_to(project)}\n")


            all_lines.extend(code)

        except:
            continue

    max_lines = MAX_PAGES * LINES_PER_PAGE

    if len(all_lines) > max_lines:

        half = max_lines // 2

        all_lines = (
            all_lines[:half]
            + ["\n// ...... 中间代码省略 ......\n"]
            + all_lines[-half:]
        )

    text = "".join(all_lines)

    p = doc.add_paragraph()

    run = p.add_run(text)

    run.font.name = "Consolas"
    run.font.size = Pt(10)

    doc.save(output)


def generate_manual(name, output):

    doc = Document()

    doc.add_heading(f"{name} 软件说明书", level=1)

    doc.add_heading("1 软件概述", level=2)
    doc.add_paragraph(
        f"{name} 是一套基于现代软件架构开发的应用系统，"
        "用于提升业务处理效率，实现数据管理与自动化操作。"
    )

    doc.add_heading("2 系统架构", level=2)
    doc.add_paragraph(
        "系统采用模块化架构设计，包括数据层、业务逻辑层和用户界面层。"
    )

    doc.add_heading("3 功能模块", level=2)

    modules = [
        "用户管理模块",
        "数据处理模块",
        "业务逻辑模块",
        "系统配置模块",
        "日志管理模块"
    ]

    for m in modules:
        doc.add_paragraph(m)

    doc.add_heading("4 运行环境", level=2)

    doc.add_paragraph("操作系统：Windows / Linux / Android")
    doc.add_paragraph("开发语言：Python / Java / C# / JavaScript")
    doc.add_paragraph("数据库：MySQL / SQLite")

    doc.save(output)


def zip_materials(path):

    zip_path = path / "软著材料.zip"

    with zipfile.ZipFile(zip_path, "w") as z:

        for file in path.iterdir():
            if file.suffix in [".docx", ".txt"]:
                z.write(file, file.name)

    print("材料已打包:", zip_path)


def main():

    #project = input("请输入项目路径: ").strip()
    project = r'D:\projects\ai2016\android\SihuaAIKeyboard\app\src'

    project = Path(project).resolve()

    if not project.exists():
        print("路径不存在")
        return

    out_dir = project / OUTPUT_DIR
    out_dir.mkdir(exist_ok=True)

    print("扫描代码...")

    files, total_lines = scan_code(project)

    declared = max(3000, int(total_lines * 0.85))

    print("代码行数:", total_lines)
    print("建议申报:", declared)

    # 项目结构
    structure = generate_structure(project)

    with open(out_dir / "3_项目结构.txt", "w", encoding="utf-8") as f:
        f.write(structure)

    # 代码统计
    with open(out_dir / "2_代码统计.txt", "w", encoding="utf-8") as f:
        f.write(f"代码文件数: {len(files)}\n")
        f.write(f"代码总行数: {total_lines}\n")
        f.write(f"建议申报行数: {declared}\n")

    # 源代码
    generate_source_doc(
        project,
        files,
        out_dir / "1_软件源代码.docx"
    )

    # 软件说明书
    generate_manual(
        project.name,
        out_dir / "4_软件说明书.docx"
    )

    # 功能列表
    with open(out_dir / "5_功能列表.txt", "w", encoding="utf-8") as f:
        f.write(
            "用户管理\n数据处理\n系统配置\n日志管理\n接口服务\n"
        )

    # 打包
    zip_materials(out_dir)

    print("\n软著材料生成完成")


if __name__ == "__main__":
    main()