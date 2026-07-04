# -*- coding: utf-8 -*-
"""
目次リンク対応の構造検証スクリプト

生成済み.docxについて、以下を確認する:
- 作品タイトル段落がHeading1スタイルになっている
- Word自動目次フィールドが入っている
- フィールド更新設定が入っている
- 任意で段組数が指定どおりになっている
"""

import argparse
import os
from zipfile import ZipFile

from docx import Document
from lxml import etree


def count_input_docx(input_dir: str) -> int:
    if not os.path.isdir(input_dir):
        return 0
    return len([
        name for name in os.listdir(input_dir)
        if name.endswith(".docx") and not name.startswith("~$")
    ])


def verify(output_path: str, input_dir: str = "Input", expected_columns: int = 0) -> bool:
    print("=" * 60)
    print("目次・見出し構造検証")
    print("=" * 60)
    print(f"検証対象: {output_path}")
    print()

    if not os.path.exists(output_path):
        print(f"[NG] ファイルが見つかりません: {output_path}")
        return False

    doc = Document(output_path)
    expected_headings = count_input_docx(input_dir)

    with ZipFile(output_path) as package:
        raw_document_xml = package.read("word/document.xml")
        document_xml = raw_document_xml.decode("utf-8")
        styles_xml = package.read("word/styles.xml").decode("utf-8")
        settings_xml = package.read("word/settings.xml").decode("utf-8")
    
    root = etree.fromstring(raw_document_xml)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    styles_root = etree.fromstring(styles_xml.encode("utf-8"))
    heading_style_ids = set()
    heading_has_outline_level = False
    for style in styles_root.xpath(".//w:style", namespaces=ns):
        style_id = style.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}styleId")
        style_name = (
            style.xpath("./w:name/@w:val", namespaces=ns) or [""]
        )[0].lower()
        outline_level = style.xpath("./w:pPr/w:outlineLvl/@w:val", namespaces=ns)
        if style_name == "heading 1" or style_id == "Heading1":
            heading_style_ids.add(style_id)
            if outline_level == ["0"]:
                heading_has_outline_level = True
    
    section_props = root.xpath(".//w:sectPr", namespaces=ns)
    first_section_text_direction = ""
    first_section_columns = ""
    if section_props:
        first_section_text_direction = (
            section_props[0].xpath("./w:textDirection/@w:val", namespaces=ns) or [""]
        )[0]
        first_section_columns = (
            section_props[0].xpath("./w:cols/@w:num", namespaces=ns) or [""]
        )[0]

    heading_titles = []
    for paragraph in doc.paragraphs:
        p_pr = paragraph._p.pPr
        if (
            p_pr is not None
            and p_pr.pStyle is not None
            and p_pr.pStyle.val in heading_style_ids
        ):
            heading_titles.append(paragraph.text)

    checks = [
        ("Heading1スタイル定義", bool(heading_style_ids)),
        ("Heading1アウトラインレベル", heading_has_outline_level),
        ("TOCフィールド", "TOC \\o" in document_xml),
        ("TOCハイパーリンク指定", "\\h" in document_xml),
        ("フィールド更新設定または更新済み目次", "updateFields" in settings_xml or "toc 1" in styles_xml.lower()),
        ("目次セクション横書き", first_section_text_direction in ("", "lrTb")),
        ("目次セクション単段", first_section_columns in ("", "1")),
    ]

    if expected_headings:
        checks.append((
            f"作品見出し数 {expected_headings}件",
            len(heading_titles) == expected_headings
        ))

    if expected_columns:
        checks.append((
            f"段組数 {expected_columns}",
            f'w:num="{expected_columns}"' in document_xml
        ))

    for label, passed in checks:
        status = "[OK]" if passed else "[NG]"
        print(f"{status} {label}")

    print()
    print("Heading1段落:")
    for title in heading_titles:
        print(f"  - {title}")

    passed_all = all(passed for _, passed in checks)
    print()
    print("[OK] 検証成功" if passed_all else "[NG] 検証失敗")
    return passed_all


def main():
    parser = argparse.ArgumentParser(description="生成済みdocxの目次・見出し構造を検証します。")
    parser.add_argument("output_path", nargs="?", default="Anthology_Complete.docx")
    parser.add_argument("--input-dir", default="Input")
    parser.add_argument("--expected-columns", type=int, default=0)
    args = parser.parse_args()

    if not verify(args.output_path, args.input_dir, args.expected_columns):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
