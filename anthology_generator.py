# -*- coding: utf-8 -*-
"""
アンソロジー生成システム

複数のWordファイル（.docx）原稿から情報を抽出し、
単一のアンソロジーファイルとして結合するシステム
"""

import os
from dataclasses import dataclass
from typing import List, Any, Optional, Dict
from docx import Document


@dataclass
class Manuscript:
    """原稿データを表現するデータクラス"""
    title: str                      # 作品タイトル
    author: str                     # 作者名（ペンネーム）
    body_paragraphs: List[Any]      # 本文の段落オブジェクトリスト（ルビなどの書式を保持）
    source_file: str                # 元ファイル名（デバッグ用）
    afterword: str = ""             # 後書き（任意、デフォルト: 空文字列）
    source_path: str = ""           # 元ファイルの絶対パス（UI並び順の照合用）


@dataclass(frozen=True)
class LayoutConfig:
    """出力レイアウト設定"""
    code: str
    label: str
    column_count: Optional[int] = None


LAYOUT_CONFIGS: Dict[str, LayoutConfig] = {
    "template": LayoutConfig("template", "テンプレート準拠", None),
    "single_column": LayoutConfig("single_column", "単段組", 1),
    "two_column": LayoutConfig("two_column", "二段組", 2),
    "three_column": LayoutConfig("three_column", "三段組", 3),
}

LAYOUT_ALIASES = {
    "テンプレート準拠": "template",
    "単段組": "single_column",
    "二段組": "two_column",
    "三段組": "three_column",
    "single": "single_column",
    "two": "two_column",
    "three": "three_column",
}


def get_layout_config(layout: str = "template") -> LayoutConfig:
    """レイアウト指定を正規化して設定を返す"""
    layout_code = LAYOUT_ALIASES.get(layout, layout)
    return LAYOUT_CONFIGS.get(layout_code, LAYOUT_CONFIGS["template"])


class FileScanner:
    """ファイル検出モジュール"""
    
    def __init__(self, input_dir: str):
        """
        Args:
            input_dir: 原稿ファイルが格納されたディレクトリパス
        """
        self.input_dir = input_dir
    
    def scan_docx_files(self) -> List[str]:
        """
        Inputディレクトリから.docxファイルを検出する
        
        Returns:
            検出された.docxファイルのパスリスト
            
        Raises:
            FileNotFoundError: ディレクトリが存在しない場合
            ValueError: .docxファイルが1つも見つからない場合
        """
        # ディレクトリの存在確認
        if not os.path.exists(self.input_dir):
            raise FileNotFoundError(f"入力ディレクトリが見つかりません: {self.input_dir}")
        
        if not os.path.isdir(self.input_dir):
            raise ValueError(f"指定されたパスはディレクトリではありません: {self.input_dir}")
        
        # .docxファイルを検出
        docx_files = []
        for filename in sorted(os.listdir(self.input_dir), key=str.lower):
            if filename.endswith('.docx') and not filename.startswith('~$'):
                file_path = os.path.join(self.input_dir, filename)
                docx_files.append(file_path)
        
        # ファイルが見つからない場合のエラー
        if not docx_files:
            raise ValueError(f"ディレクトリ内に.docxファイルが見つかりません: {self.input_dir}")
        
        return docx_files


class MetadataExtractor:
    """メタデータ抽出モジュール"""
    
    def extract_from_table(self, doc: Document) -> dict:
        """
        ドキュメント内のテーブルからメタデータを抽出する
        
        Args:
            doc: python-docxのDocumentオブジェクト
        
        Returns:
            {
                'title': str,
                'author': str,
                'afterword': str
            }
        
        Raises:
            ValueError: 必要なメタデータが見つからない場合
        """
        metadata = {
            'title': None,
            'author': None,
            'afterword': ""
        }
        
        # ドキュメント内の全テーブルを走査
        for table in doc.tables:
            for row in table.rows:
                # 最低2列必要
                if len(row.cells) < 2:
                    continue
                
                # 第1列のテキストを取得（キー）
                key = row.cells[0].text.strip()
                # 第2列のテキストを取得（値）
                value = row.cells[1].text.strip()
                
                # 各メタデータを検出して抽出
                if key == "タイトル":
                    metadata['title'] = value
                elif key == "作者":
                    metadata['author'] = value
                elif key == "後書き":
                    metadata['afterword'] = value
        
        # 必要な項目が全て揃っているか確認（後書きは任意）
        if metadata['title'] is None:
            raise ValueError("メタデータに「タイトル」が見つかりません")
        if metadata['author'] is None:
            raise ValueError("メタデータに「作者」が見つかりません")
        
        return metadata


class BodyTextExtractor:
    """本文抽出モジュール"""
    
    BODY_MARKER = "──以下本文──"
    
    def extract_body(self, doc: Document) -> List[Any]:
        """
        ドキュメントから本文段落を抽出する
        
        「──以下本文──」マーカー以降の全段落を本文として抽出し、
        段落オブジェクトをそのまま保持（ルビなどの書式情報を保持）
        
        Args:
            doc: python-docxのDocumentオブジェクト
        
        Returns:
            本文の段落オブジェクトリスト（マーカー以降の段落）
        
        Raises:
            ValueError: 本文マーカーが見つからない場合
        """
        body_paragraphs = []
        marker_found = False
        
        # ドキュメントの全段落を順次走査
        for paragraph in doc.paragraphs:
            # マーカーを検出
            if self.BODY_MARKER in paragraph.text:
                marker_found = True
                continue  # マーカー自体は本文に含めない
            
            # マーカー以降の段落オブジェクトを保存
            if marker_found:
                body_paragraphs.append(paragraph)
        
        # マーカーが見つからない場合はエラー
        if not marker_found:
            raise ValueError(f"本文マーカー「{self.BODY_MARKER}」が見つかりません")
        
        return body_paragraphs


class ManuscriptSorter:
    """ソートモジュール"""

    @staticmethod
    def sort_by_file_order(manuscripts: List[Manuscript], ordered_file_paths: List[str]) -> List[Manuscript]:
        """
        UIなどから渡されたファイル順で原稿データを並べる。
        """
        order_map = {
            os.path.normcase(os.path.abspath(path)): index
            for index, path in enumerate(ordered_file_paths)
        }
        return sorted(
            manuscripts,
            key=lambda m: order_map.get(
                os.path.normcase(os.path.abspath(m.source_path or m.source_file)),
                len(order_map)
            )
        )


class ManuscriptProcessor:
    """原稿処理統合モジュール"""
    
    def __init__(self):
        """
        MetadataExtractorとBodyTextExtractorを初期化
        """
        self.metadata_extractor = MetadataExtractor()
        self.body_extractor = BodyTextExtractor()
    
    def process_file(self, file_path: str) -> Manuscript:
        """
        単一の原稿ファイルを処理し、全情報を抽出する
        
        Args:
            file_path: 原稿ファイルのパス
        
        Returns:
            抽出された原稿データ（Manuscriptオブジェクト）
        
        Raises:
            Exception: ファイル処理中のエラー（詳細なエラーメッセージを含む）
        """
        try:
            # ファイル名を取得（デバッグ用）
            source_filename = os.path.basename(file_path)
            
            # Wordドキュメントを読み込む
            doc = Document(file_path)
            
            # メタデータを抽出
            metadata = self.metadata_extractor.extract_from_table(doc)
            
            # 本文を抽出
            body_paragraphs = self.body_extractor.extract_body(doc)
            
            # Manuscriptオブジェクトを生成
            manuscript = Manuscript(
                title=metadata['title'],
                author=metadata['author'],
                body_paragraphs=body_paragraphs,
                source_file=source_filename,
                afterword=metadata['afterword'],
                source_path=os.path.abspath(file_path)
            )
            
            return manuscript
            
        except ValueError as e:
            # メタデータや本文抽出のエラー
            raise Exception(f"ファイル '{os.path.basename(file_path)}' の処理中にエラーが発生しました: {str(e)}")
        except Exception as e:
            # その他のエラー（ファイル読み込みエラーなど）
            raise Exception(f"ファイル '{os.path.basename(file_path)}' の処理中に予期しないエラーが発生しました: {str(e)}")


class AnthologyWriter:
    """結合・出力モジュール"""
    
    STYLE_TITLE = "Anthology_Title"
    STYLE_AUTHOR = "Anthology_Author"
    STYLE_BODY = "Anthology_Body"
    
    # 目次用スタイル
    STYLE_TOC_TITLE = "TOC_Title"
    STYLE_TOC_HEADING = "TOC_Heading"
    STYLE_TOC_TABLE = "TOC_Table"
    STYLE_HEADING1_ID = "Heading1"
    STYLE_HEADING1_NAME = "heading 1"
    
    def __init__(self, template_path: str, layout: str = "template"):
        """
        テンプレートファイルを読み込む
        
        Args:
            template_path: テンプレートファイルのパス
            layout: 出力レイアウト（template, single_column, two_column, three_column）
            
        Raises:
            FileNotFoundError: テンプレートファイルが存在しない場合
            Exception: テンプレートファイルの読み込みに失敗した場合
        """
        self.layout_config = get_layout_config(layout)
        
        # テンプレートファイルの存在確認
        if not os.path.exists(template_path):
            raise FileNotFoundError(f"テンプレートファイルが見つかりません: {template_path}")
        
        try:
            # テンプレートファイルを読み込む
            self.template_doc = Document(template_path)
            
            # テンプレートの既存段落を全て削除（縦書き設定やスタイルは保持）
            # 段落を逆順で削除（インデックスのずれを防ぐため）
            for paragraph in reversed(self.template_doc.paragraphs):
                p_element = paragraph._element
                p_element.getparent().remove(p_element)
            
            self._ensure_heading1_style()
            self._apply_layout_to_sections()
            self._enable_update_fields_on_open()
        except Exception as e:
            raise Exception(f"テンプレートファイルの読み込みに失敗しました: {str(e)}")
    
    def _find_style_element_by_id(self, style_id: str):
        """styles.xmlから指定styleIdのスタイル要素を探す"""
        from docx.oxml.ns import qn
        
        for style_element in self.template_doc.styles.element.findall(qn('w:style')):
            if style_element.get(qn('w:styleId')) == style_id:
                return style_element
        return None
    
    def _set_child_val(self, parent, tag: str, value: str):
        """指定した子要素のw:valを設定する。存在しなければ追加する。"""
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        
        child = parent.find(qn(tag))
        if child is None:
            child = OxmlElement(tag)
            parent.append(child)
        child.set(qn('w:val'), value)
        return child
    
    def _ensure_heading1_style(self):
        """
        作品タイトル用にHeading1スタイルを用意する。
        
        テンプレートにHeading 1が実体定義されていない場合は、
        Anthology_Titleの見た目を引き継いだHeading1を生成する。
        """
        from copy import deepcopy
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        
        heading_style = self._find_style_element_by_id(self.STYLE_HEADING1_ID)
        if heading_style is None:
            source_style = self._find_style_element_by_id(self.STYLE_TITLE)
            heading_style = deepcopy(source_style) if source_style is not None else OxmlElement('w:style')
            heading_style.set(qn('w:type'), 'paragraph')
            heading_style.set(qn('w:styleId'), self.STYLE_HEADING1_ID)
            heading_style.attrib.pop(qn('w:customStyle'), None)
            self.template_doc.styles.element.append(heading_style)
        
        self._set_child_val(heading_style, 'w:name', self.STYLE_HEADING1_NAME)
        self._set_child_val(heading_style, 'w:uiPriority', '9')
        
        q_format = heading_style.find(qn('w:qFormat'))
        if q_format is None:
            heading_style.append(OxmlElement('w:qFormat'))
        
        p_pr = heading_style.find(qn('w:pPr'))
        if p_pr is None:
            p_pr = OxmlElement('w:pPr')
            heading_style.append(p_pr)
        
        outline_level = p_pr.find(qn('w:outlineLvl'))
        if outline_level is None:
            outline_level = OxmlElement('w:outlineLvl')
            p_pr.append(outline_level)
        outline_level.set(qn('w:val'), '0')
    
    def _set_paragraph_style_id(self, paragraph, style_id: str):
        """段落へstyleIdを直接設定する"""
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        
        p_pr = paragraph._p.get_or_add_pPr()
        p_style = p_pr.find(qn('w:pStyle'))
        if p_style is None:
            p_style = OxmlElement('w:pStyle')
            p_pr.insert(0, p_style)
        p_style.set(qn('w:val'), style_id)
    
    def _apply_layout_to_sections(self):
        """選択された段組レイアウトを全セクションへ適用する"""
        if self.layout_config.column_count is None:
            return
        
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        
        for section in self.template_doc.sections:
            sect_pr = section._sectPr
            cols = sect_pr.find(qn('w:cols'))
            if cols is None:
                cols = OxmlElement('w:cols')
                sect_pr.append(cols)
            
            for col in list(cols.findall(qn('w:col'))):
                cols.remove(col)
            
            cols.set(qn('w:num'), str(self.layout_config.column_count))
            if self.layout_config.column_count == 1:
                cols.attrib.pop(qn('w:space'), None)
                cols.attrib.pop(qn('w:equalWidth'), None)
            else:
                cols.set(qn('w:equalWidth'), '1')
    
    def _enable_update_fields_on_open(self):
        """Wordで開いたときに目次フィールドを更新対象にする"""
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        
        settings = self.template_doc.settings.element
        update_fields = settings.find(qn('w:updateFields'))
        if update_fields is None:
            update_fields = OxmlElement('w:updateFields')
            settings.append(update_fields)
        update_fields.set(qn('w:val'), 'true')
    
    def calculate_page_numbers(self, manuscripts: List[Manuscript]) -> List[int]:
        """
        各作品の開始ページ番号を計算する
        
        目次ページを1ページ目として、各作品の開始ページ番号を累積的に計算する。
        ページ数の推定は段落数ベースで行う（1ページ約20段落と仮定）。
        
        Args:
            manuscripts: ソート済み原稿データのリスト
        
        Returns:
            各作品の開始ページ番号のリスト
        """
        page_numbers = []
        current_page = 2  # 目次ページの次から開始（目次は1ページ目）
        
        for manuscript in manuscripts:
            # 現在の作品の開始ページを記録
            page_numbers.append(current_page)
            
            # 簡易的なページ数推定（1ページあたり約20段落と仮定）
            paragraph_count = len(manuscript.body_paragraphs)
            estimated_pages = max(1, (paragraph_count + 19) // 20)
            
            # 次の作品の開始ページを計算
            current_page += estimated_pages
        
        return page_numbers
    
    def _add_toc_field(self):
        """見出し1を対象にしたWord自動目次フィールドを追加する"""
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.shared import Pt
        
        paragraph = self.template_doc.add_paragraph()
        paragraph.paragraph_format.left_indent = Pt(36)
        paragraph.paragraph_format.right_indent = Pt(36)
        paragraph.paragraph_format.space_before = Pt(6)
        paragraph.paragraph_format.space_after = Pt(6)
        
        begin_run = paragraph.add_run()
        begin = OxmlElement('w:fldChar')
        begin.set(qn('w:fldCharType'), 'begin')
        begin.set(qn('w:dirty'), 'true')
        begin_run._r.append(begin)
        
        instruction_run = paragraph.add_run()
        instruction = OxmlElement('w:instrText')
        instruction.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        instruction.text = ' TOC \\o "1-1" \\h \\z \\u '
        instruction_run._r.append(instruction)
        
        separate_run = paragraph.add_run()
        separate = OxmlElement('w:fldChar')
        separate.set(qn('w:fldCharType'), 'separate')
        separate_run._r.append(separate)
        
        paragraph.add_run('目次を更新するには、Wordでこの文書を開いてフィールドを更新してください。')
        
        end_run = paragraph.add_run()
        end = OxmlElement('w:fldChar')
        end.set(qn('w:fldCharType'), 'end')
        end_run._r.append(end)
    
    def _set_text_direction(self, sect_pr, value: str):
        """セクションの文字方向を設定する"""
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        
        text_direction = sect_pr.find(qn('w:textDirection'))
        if text_direction is None:
            text_direction = OxmlElement('w:textDirection')
            sect_pr.append(text_direction)
        text_direction.set(qn('w:val'), value)
    
    def _set_section_columns(self, sect_pr, count: int):
        """セクションの段組数を設定する"""
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        
        cols = sect_pr.find(qn('w:cols'))
        if cols is None:
            cols = OxmlElement('w:cols')
            sect_pr.append(cols)
        for col in list(cols.findall(qn('w:col'))):
            cols.remove(col)
        cols.set(qn('w:num'), str(count))
        if count == 1:
            cols.attrib.pop(qn('w:space'), None)
            cols.attrib.pop(qn('w:equalWidth'), None)
        else:
            cols.set(qn('w:equalWidth'), '1')
    
    def _add_toc_section_break(self):
        """
        目次ページ用の横書きセクションを確定し、次ページから本文セクションへ戻す。
        """
        from copy import deepcopy
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        
        body_sect_pr = self.template_doc._element.body.sectPr
        toc_sect_pr = deepcopy(body_sect_pr)
        
        section_type = toc_sect_pr.find(qn('w:type'))
        if section_type is None:
            section_type = OxmlElement('w:type')
            toc_sect_pr.insert(0, section_type)
        section_type.set(qn('w:val'), 'nextPage')
        
        self._set_text_direction(toc_sect_pr, 'lrTb')
        self._set_section_columns(toc_sect_pr, 1)
        
        paragraph = self.template_doc.add_paragraph()
        p_pr = paragraph._p.get_or_add_pPr()
        p_pr.append(toc_sect_pr)
    
    def _add_horizontal_rule(self):
        """目次ページ用の横罫線を追加する"""
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.shared import Pt
        
        paragraph = self.template_doc.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(10)
        p_pr = paragraph._p.get_or_add_pPr()
        
        borders = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '12')
        bottom.set(qn('w:space'), '1')
        bottom.set(qn('w:color'), '000000')
        borders.append(bottom)
        p_pr.append(borders)
    
    def _write_table_of_contents_legacy(self, manuscripts: List[Manuscript], anthology_title: str = "アンソロジー"):
        """
        目次ページを生成する
        
        アンソロジータイトル、「目次」見出し、Word自動目次フィールドを生成する。
        ページ番号はWord側のフィールド更新で確定する。
        
        Args:
            manuscripts: ソート済み原稿データのリスト
            anthology_title: 目次ページに表示するアンソロジータイトル（デフォルト: "アンソロジー"）
        
        Raises:
            Exception: 目次ページ生成中にエラーが発生した場合
        """
        try:
            from docx.oxml import parse_xml
            import xml.sax.saxutils as saxutils
            
            escaped_title = saxutils.escape(anthology_title)
            
            # アンソロジータイトルを横書きテキストボックスに追加
            title_para = self.template_doc.add_paragraph()
            
            # テキストボックスのXMLを作成（横書き設定）
            textbox_xml = f'''
            <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <w:r>
                    <w:drawing>
                        <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                            <wp:simplePos x="0" y="0"/>
                            <wp:positionH relativeFrom="page">
                                <wp:align>center</wp:align>
                            </wp:positionH>
                            <wp:positionV relativeFrom="page">
                                <wp:posOffset>600000</wp:posOffset>
                            </wp:positionV>
                            <wp:extent cx="4000000" cy="1000000"/>
                            <wp:effectExtent l="0" t="0" r="0" b="0"/>
                            <wp:wrapNone/>
                            <wp:docPr id="1" name="TextBox 1"/>
                            <a:graphic>
                                <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                                    <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                                        <wps:cNvSpPr>
                                            <a:spLocks noChangeArrowheads="1"/>
                                        </wps:cNvSpPr>
                                        <wps:spPr>
                                            <a:xfrm>
                                                <a:off x="0" y="0"/>
                                                <a:ext cx="4000000" cy="600000"/>
                                            </a:xfrm>
                                            <a:prstGeom prst="rect">
                                                <a:avLst/>
                                            </a:prstGeom>
                                            <a:noFill/>
                                            <a:ln>
                                                <a:noFill/>
                                            </a:ln>
                                        </wps:spPr>
                                        <wps:txbx>
                                            <w:txbxContent>
                                                <w:p>
                                                    <w:pPr>
                                                        <w:jc w:val="center"/>
                                                    </w:pPr>
                                                    <w:r>
                                                        <w:rPr>
                                                            <w:sz w:val="68"/>
                                                            <w:szCs w:val="68"/>
                                                        </w:rPr>
                                                        <w:t>{escaped_title}</w:t>
                                                    </w:r>
                                                </w:p>
                                            </w:txbxContent>
                                        </wps:txbx>
                                        <wps:bodyPr rot="0" vert="horz"/>
                                    </wps:wsp>
                                </a:graphicData>
                            </a:graphic>
                        </wp:anchor>
                    </w:drawing>
                </w:r>
            </w:p>
            '''
            
            # XMLをパースして段落要素を置き換え
            new_para_element = parse_xml(textbox_xml)
            title_para._element.getparent().replace(title_para._element, new_para_element)
            
            # アンソロジータイトルの下に線を引くための空のテキストボックスを追加
            underline_para = self.template_doc.add_paragraph()
            
            underline_textbox_xml = f'''
            <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                <w:r>
                    <w:drawing>
                        <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658239" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                            <wp:simplePos x="0" y="0"/>
                            <wp:positionH relativeFrom="page">
                                <wp:align>center</wp:align>
                            </wp:positionH>
                            <wp:positionV relativeFrom="page">
                                <wp:posOffset>1400000</wp:posOffset>
                            </wp:positionV>
                            <wp:extent cx="4000000" cy="12700"/>
                            <wp:effectExtent l="0" t="0" r="0" b="0"/>
                            <wp:wrapNone/>
                            <wp:docPr id="10" name="UnderlineBox"/>
                            <a:graphic>
                                <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                                    <wps:wsp>
                                        <wps:cNvSpPr>
                                            <a:spLocks noChangeArrowheads="1"/>
                                        </wps:cNvSpPr>
                                        <wps:spPr>
                                            <a:xfrm>
                                                <a:off x="0" y="0"/>
                                                <a:ext cx="4000000" cy="12700"/>
                                            </a:xfrm>
                                            <a:prstGeom prst="rect">
                                                <a:avLst/>
                                            </a:prstGeom>
                                            <a:solidFill>
                                                <a:srgbClr val="000000"/>
                                            </a:solidFill>
                                            <a:ln>
                                                <a:noFill/>
                                            </a:ln>
                                        </wps:spPr>
                                        <wps:txbx>
                                            <w:txbxContent>
                                                <w:p/>
                                            </w:txbxContent>
                                        </wps:txbx>
                                        <wps:bodyPr rot="0" vert="horz"/>
                                    </wps:wsp>
                                </a:graphicData>
                            </a:graphic>
                        </wp:anchor>
                    </w:drawing>
                </w:r>
            </w:p>
            '''
            
            new_underline_element = parse_xml(underline_textbox_xml)
            underline_para._element.getparent().replace(underline_para._element, new_underline_element)
            
            # 「目次」見出しを横書きテキストボックスに追加
            heading_para = self.template_doc.add_paragraph()
            
            heading_textbox_xml = f'''
            <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <w:r>
                    <w:drawing>
                        <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658241" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                            <wp:simplePos x="0" y="0"/>
                            <wp:positionH relativeFrom="page">
                                <wp:posOffset>720000</wp:posOffset>
                            </wp:positionH>
                            <wp:positionV relativeFrom="page">
                                <wp:posOffset>1300000</wp:posOffset>
                            </wp:positionV>
                            <wp:extent cx="2000000" cy="500000"/>
                            <wp:effectExtent l="0" t="0" r="0" b="0"/>
                            <wp:wrapNone/>
                            <wp:docPr id="2" name="TextBox 2"/>
                            <a:graphic>
                                <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                                    <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                                        <wps:cNvSpPr>
                                            <a:spLocks noChangeArrowheads="1"/>
                                        </wps:cNvSpPr>
                                        <wps:spPr>
                                            <a:xfrm>
                                                <a:off x="0" y="0"/>
                                                <a:ext cx="2000000" cy="500000"/>
                                            </a:xfrm>
                                            <a:prstGeom prst="rect">
                                                <a:avLst/>
                                            </a:prstGeom>
                                            <a:noFill/>
                                            <a:ln>
                                                <a:noFill/>
                                            </a:ln>
                                        </wps:spPr>
                                        <wps:txbx>
                                            <w:txbxContent>
                                                <w:p>
                                                    <w:pPr>
                                                        <w:jc w:val="left"/>
                                                    </w:pPr>
                                                    <w:r>
                                                        <w:rPr>
                                                            <w:sz w:val="32"/>
                                                            <w:szCs w:val="32"/>
                                                        </w:rPr>
                                                        <w:t>目次</w:t>
                                                    </w:r>
                                                </w:p>
                                            </w:txbxContent>
                                        </wps:txbx>
                                        <wps:bodyPr rot="0" vert="horz"/>
                                    </wps:wsp>
                                </a:graphicData>
                            </a:graphic>
                        </wp:anchor>
                    </w:drawing>
                </w:r>
            </w:p>
            '''
            
            new_heading_element = parse_xml(heading_textbox_xml)
            heading_para._element.getparent().replace(heading_para._element, new_heading_element)
            
            self._add_toc_field()
            
            # 改ページを追加
            self.template_doc.add_page_break()
            
        except Exception as e:
            # 目次生成中の例外を適切にキャッチして再スロー
            raise Exception(f"目次ページの生成中にエラーが発生しました: {str(e)}")
    
    def write_table_of_contents(self, manuscripts: List[Manuscript], anthology_title: str = "アンソロジー"):
        """
        横書き目次ページを生成する。
        
        目次ページのみ横書きセクションにし、次ページからテンプレート本来の
        本文セクションへ戻す。目次本体はWordのTOCフィールドで生成する。
        """
        try:
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            from docx.shared import Pt
            
            title_paragraph = self.template_doc.add_paragraph()
            title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            title_paragraph.paragraph_format.space_before = Pt(26)
            title_paragraph.paragraph_format.space_after = Pt(6)
            title_run = title_paragraph.add_run(anthology_title)
            title_run.font.size = Pt(34)
            title_run.font.bold = True
            
            self._add_horizontal_rule()
            
            toc_heading = self.template_doc.add_paragraph()
            toc_heading.paragraph_format.left_indent = Pt(36)
            toc_heading.paragraph_format.space_before = Pt(2)
            toc_heading.paragraph_format.space_after = Pt(12)
            heading_run = toc_heading.add_run("目次")
            heading_run.font.size = Pt(16)
            
            self._add_toc_field()
            self._add_toc_section_break()
            
        except Exception as e:
            raise Exception(f"目次ページの生成中にエラーが発生しました: {str(e)}")
    
    def write_anthology(self, manuscripts: List[Manuscript], output_path: str):
        """
        ソート済み原稿データを結合してアンソロジーファイルを生成する
        
        各原稿について：
        - タイトルをHeading 1スタイルで追加（PDF目次リンク用）
        - 作者名をAnthology_Authorスタイルで追加
        - 本文の各段落をAnthology_Bodyスタイルで追加（ルビなどの書式を保持）
        - 作品ごとに改ページを追加（最後の作品を除く）
        
        Args:
            manuscripts: ソート済み原稿データのリスト
            output_path: 出力ファイルのパス
            
        Raises:
            Exception: ファイル書き込みに失敗した場合
        """
        try:
            # 確定済みの一覧順に従って各原稿を順次書き込む
            for index, manuscript in enumerate(manuscripts):
                # タイトルを追加（Heading 1スタイル。見た目はAnthology_Titleを継承）
                title_paragraph = self.template_doc.add_paragraph(manuscript.title)
                self._set_paragraph_style_id(title_paragraph, self.STYLE_HEADING1_ID)
                
                # 作者名を追加（Anthology_Authorスタイル）
                author_paragraph = self.template_doc.add_paragraph(manuscript.author)
                author_paragraph.style = self.STYLE_AUTHOR
                
                # 本文の各段落をコピー（ルビなどの書式を保持）
                for source_paragraph in manuscript.body_paragraphs:
                    from copy import deepcopy
                    
                    # 新しい段落を作成してスタイルを適用
                    new_paragraph = self.template_doc.add_paragraph()
                    new_paragraph.style = self.STYLE_BODY
                    
                    # 元の段落のrun要素（テキストとルビを含む）をXMLレベルでコピー
                    for element in source_paragraph._element:
                        # run要素（w:r）とその他の要素をコピー
                        if element.tag.endswith('}r') or element.tag == '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r':
                            # run要素をディープコピーして追加
                            new_paragraph._element.append(deepcopy(element))
                
                # 全ての作品の後に改ページを追加（後書きページのため）
                self.template_doc.add_page_break()
            
        except Exception as e:
            raise Exception(f"アンソロジーファイルの生成中にエラーが発生しました: {str(e)}")
    
    def write_afterword_page(self, manuscripts: List[Manuscript]):
        """
        後書きページを生成する
        
        横書きテキストボックス内に各作品の後書きを一覧順で配置する。
        各後書きは「後書き　作者名」「改行」「後書き内容」の順で表示される。
        
        Args:
            manuscripts: ソート済み原稿データのリスト
        
        Raises:
            Exception: 後書きページ生成中にエラーが発生した場合
        """
        try:
            from docx.oxml import parse_xml
            import xml.sax.saxutils as saxutils
            
            # 後書きが存在する作品のみをフィルタリング
            manuscripts_with_afterword = [m for m in manuscripts if m.afterword.strip()]
            
            # 後書きが1つもない場合はページを生成しない
            if not manuscripts_with_afterword:
                return
            
            # 横書きテキストボックスを作成するための段落を追加
            afterword_para = self.template_doc.add_paragraph()
            
            # テキストボックス内のコンテンツを構築
            content_lines = []
            for manuscript in manuscripts_with_afterword:
                content_lines.append(f"後書き　{manuscript.author}")
                content_lines.append("")  # 改行
                content_lines.append(manuscript.afterword)
                content_lines.append("")  # 作品間の空行
            
            # 最後の空行を削除
            if content_lines and content_lines[-1] == "":
                content_lines.pop()
            
            content_text = "\n".join(content_lines)
            
            # XMLエスケープ処理
            escaped_content = saxutils.escape(content_text)
            
            # 改行を<w:br/>タグに変換
            formatted_content = escaped_content.replace("\n", "</w:t><w:br/><w:t>")
            
            # テキストボックスのXMLを作成
            textbox_xml = f'''
            <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                <w:r>
                    <w:drawing>
                        <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658242" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                            <wp:simplePos x="0" y="0"/>
                            <wp:positionH relativeFrom="page">
                                <wp:posOffset>720000</wp:posOffset>
                            </wp:positionH>
                            <wp:positionV relativeFrom="page">
                                <wp:posOffset>720000</wp:posOffset>
                            </wp:positionV>
                            <wp:extent cx="10000000" cy="18000000"/>
                            <wp:effectExtent l="0" t="0" r="0" b="0"/>
                            <wp:wrapNone/>
                            <wp:docPr id="100" name="AfterwordBox"/>
                            <a:graphic>
                                <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                                    <wps:wsp>
                                        <wps:cNvSpPr>
                                            <a:spLocks noChangeArrowheads="1"/>
                                        </wps:cNvSpPr>
                                        <wps:spPr>
                                            <a:xfrm>
                                                <a:off x="0" y="0"/>
                                                <a:ext cx="10000000" cy="18000000"/>
                                            </a:xfrm>
                                            <a:prstGeom prst="rect">
                                                <a:avLst/>
                                            </a:prstGeom>
                                            <a:noFill/>
                                            <a:ln>
                                                <a:noFill/>
                                            </a:ln>
                                        </wps:spPr>
                                        <wps:txbx>
                                            <w:txbxContent>
                                                <w:p>
                                                    <w:pPr>
                                                        <w:jc w:val="left"/>
                                                    </w:pPr>
                                                    <w:r>
                                                        <w:rPr>
                                                            <w:sz w:val="22"/>
                                                            <w:szCs w:val="22"/>
                                                        </w:rPr>
                                                        <w:t>{formatted_content}</w:t>
                                                    </w:r>
                                                </w:p>
                                            </w:txbxContent>
                                        </wps:txbx>
                                        <wps:bodyPr rot="0" vert="horz"/>
                                    </wps:wsp>
                                </a:graphicData>
                            </a:graphic>
                        </wp:anchor>
                    </w:drawing>
                </w:r>
            </w:p>
            '''
            
            # XMLをパースして段落要素を置き換え
            new_para_element = parse_xml(textbox_xml)
            afterword_para._element.getparent().replace(afterword_para._element, new_para_element)
            
        except Exception as e:
            raise Exception(f"後書きページの生成中にエラーが発生しました: {str(e)}")
    
    def append_matubi_page(self, matubi_path: str):
        """
        matubi.docxの内容を最後のページに追加する
        
        Args:
            matubi_path: matubi.docxファイルのパス
        
        Raises:
            FileNotFoundError: matubi.docxが見つからない場合
            Exception: ページ追加中にエラーが発生した場合
        """
        try:
            # matubi.docxの存在確認
            if not os.path.exists(matubi_path):
                raise FileNotFoundError(f"matubi.docxが見つかりません: {matubi_path}")
            
            # matubi.docxを読み込む
            matubi_doc = Document(matubi_path)
            
            # 改ページを追加
            self.template_doc.add_page_break()
            
            # matubi.docxの全段落をコピー
            from copy import deepcopy
            for source_paragraph in matubi_doc.paragraphs:
                # 新しい段落を作成
                new_paragraph = self.template_doc.add_paragraph()
                
                # 段落のスタイルをコピー
                if source_paragraph.style:
                    try:
                        new_paragraph.style = source_paragraph.style
                    except KeyError:
                        # スタイルが存在しない場合はデフォルトを使用
                        pass
                
                # 段落の書式設定をコピー
                if source_paragraph.paragraph_format:
                    new_paragraph.paragraph_format.alignment = source_paragraph.paragraph_format.alignment
                
                # run要素（テキストと書式）をXMLレベルでコピー
                for element in source_paragraph._element:
                    if element.tag.endswith('}r') or element.tag == '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r':
                        new_paragraph._element.append(deepcopy(element))
            
            # matubi.docxのテーブルもコピー
            for source_table in matubi_doc.tables:
                # テーブルの要素をディープコピー
                new_table_element = deepcopy(source_table._element)
                self.template_doc._element.body.append(new_table_element)
            
        except FileNotFoundError:
            raise
        except Exception as e:
            raise Exception(f"matubi.docxの追加中にエラーが発生しました: {str(e)}")


class AnthologyGenerator:
    """メインクラス - 全体の処理フローを統括する"""
    
    def __init__(
        self,
        input_dir: str,
        template_path: str,
        output_path: str,
        anthology_title: str = "アンソロジー",
        layout: str = "template",
        ordered_file_paths: Optional[List[str]] = None
    ):
        """
        アンソロジー生成システムを初期化する
        
        Args:
            input_dir: 入力ディレクトリパス（原稿ファイルが格納されている）
            template_path: テンプレートファイルパス
            output_path: 出力ファイルパス
            anthology_title: 目次ページに表示するアンソロジータイトル（デフォルト: "アンソロジー"）
            layout: 出力レイアウト（template, single_column, two_column, three_column）
            ordered_file_paths: UI上の並び順で確定した原稿ファイルパス
        """
        self.input_dir = input_dir
        self.template_path = template_path
        self.output_path = output_path
        self.anthology_title = anthology_title
        self.layout_config = get_layout_config(layout)
        self.ordered_file_paths = [
            os.path.abspath(path) for path in ordered_file_paths
        ] if ordered_file_paths else None
    
    def generate_with_callback(self, callback):
        """
        アンソロジー生成の全処理を実行し、進捗をコールバック関数に送信する
        
        処理フロー:
        1. FileScannerでファイルを検出
        2. 各ファイルをManuscriptProcessorで処理
        3. ManuscriptSorterでソート
        4. AnthologyWriterで結合・出力
        
        Args:
            callback: 進捗メッセージを受け取るコールバック関数 callback(message: str)
        """
        callback("=" * 60)
        callback("アンソロジー生成システム")
        callback("=" * 60)
        
        # 統計情報を記録する変数
        total_files_detected = 0
        success_count = 0
        error_count = 0
        error_files = []  # エラーが発生したファイルのリスト
        
        # ステップ1: ファイル検出
        callback(f"\n[1/8] 原稿ファイルを検出中...")
        
        if self.ordered_file_paths:
            docx_files = self.ordered_file_paths
            total_files_detected = len(docx_files)
            callback("  UI上の原稿一覧を使用します")
            callback(f"  ✓ {total_files_detected}個のファイルを受け取りました")
            for file_path in docx_files:
                callback(f"    - {os.path.basename(file_path)}")
        else:
            callback(f"  入力ディレクトリ: {self.input_dir}")
            try:
                scanner = FileScanner(self.input_dir)
                docx_files = scanner.scan_docx_files()
                total_files_detected = len(docx_files)
                callback(f"  ✓ {total_files_detected}個のファイルを検出しました")
                for file_path in docx_files:
                    callback(f"    - {os.path.basename(file_path)}")
            except (FileNotFoundError, ValueError) as e:
                callback(f"  ✗ エラー: {str(e)}")
                callback("\n" + "=" * 60)
                callback("処理を中断しました")
                callback("=" * 60)
                return False
        
        # ステップ2: 各ファイルを処理
        callback(f"\n[2/8] 原稿ファイルを処理中...")
        
        processor = ManuscriptProcessor()
        manuscripts = []
        
        for file_path in docx_files:
            filename = os.path.basename(file_path)
            try:
                callback(f"  処理中: {filename}")
                manuscript = processor.process_file(file_path)
                manuscripts.append(manuscript)
                success_count += 1
                callback(f"    ✓ 成功 - タイトル: 「{manuscript.title}」, 作者: {manuscript.author}")
            except Exception as e:
                error_count += 1
                error_files.append({'filename': filename, 'error': str(e)})
                callback(f"    ✗ 失敗 - {str(e)}")
        
        callback(f"\n  ファイル処理統計:")
        callback(f"    検出: {total_files_detected}件")
        callback(f"    成功: {success_count}件")
        callback(f"    失敗: {error_count}件")
        
        # エラーが発生したファイルの詳細を表示
        if error_files:
            callback(f"\n  エラー詳細:")
            for error_info in error_files:
                callback(f"    ✗ {error_info['filename']}")
                callback(f"      理由: {error_info['error']}")
        
        # 処理できた原稿がない場合は終了
        if not manuscripts:
            callback("\n" + "=" * 60)
            callback("処理できた原稿がありません。処理を終了します。")
            callback("=" * 60)
            return False
        
        # ステップ3: 並び順確定
        callback(f"\n[3/8] 原稿の一覧順を適用中...")
        if self.ordered_file_paths:
            sorted_manuscripts = ManuscriptSorter.sort_by_file_order(manuscripts, self.ordered_file_paths)
        else:
            sorted_manuscripts = ManuscriptSorter.sort_by_file_order(manuscripts, docx_files)
        callback(f"  ✓ {len(sorted_manuscripts)}件の原稿を一覧順で確定しました")
        callback("  生成順:")
        for i, manuscript in enumerate(sorted_manuscripts, 1):
            callback(f"    {i}. {manuscript.title} - {manuscript.author}")
        
        # ステップ4: 目次ページ生成
        callback(f"\n[4/8] 目次ページを生成中...")
        callback(f"  テンプレート: {self.template_path}")
        callback(f"  レイアウト: {self.layout_config.label}")
        
        try:
            writer = AnthologyWriter(self.template_path, self.layout_config.code)
            writer.write_table_of_contents(sorted_manuscripts, self.anthology_title)
            callback(f"  ✓ 目次ページを生成しました")
        except Exception as e:
            callback(f"  ✗ エラー: {str(e)}")
            callback("\n" + "=" * 60)
            callback("目次ページの生成に失敗しました")
            callback("=" * 60)
            return False
        
        # ステップ5: 作品ページ生成
        callback(f"\n[5/8] 作品ページを生成中...")
        
        try:
            writer.write_anthology(sorted_manuscripts, self.output_path)
            callback(f"  ✓ 作品ページを生成しました")
        except Exception as e:
            callback(f"  ✗ エラー: {str(e)}")
            callback("\n" + "=" * 60)
            callback("作品ページの生成に失敗しました")
            callback("=" * 60)
            return False
        
        # ステップ6: 後書きページ生成
        callback(f"\n[6/8] 後書きページを生成中...")
        
        try:
            writer.write_afterword_page(sorted_manuscripts)
            callback(f"  ✓ 後書きページを生成しました")
        except Exception as e:
            callback(f"  ✗ エラー: {str(e)}")
            callback("\n" + "=" * 60)
            callback("後書きページの生成に失敗しました")
            callback("=" * 60)
            return False
        
        # ステップ7: matubi.docxを最後に追加
        callback(f"\n[7/8] matubi.docxを最後のページに追加中...")
        matubi_path = os.path.join(os.path.dirname(os.path.abspath(self.template_path)), "matubi.docx")
        
        try:
            writer.append_matubi_page(matubi_path)
            callback(f"  ✓ matubi.docxを追加しました")
        except FileNotFoundError as e:
            callback(f"  ⚠ 警告: {str(e)}")
            callback(f"  matubi.docxが見つからないため、スキップしました")
        except Exception as e:
            callback(f"  ✗ エラー: {str(e)}")
            callback("\n" + "=" * 60)
            callback("matubi.docxの追加に失敗しました")
            callback("=" * 60)
            return False
        
        # ステップ8: ファイル保存
        callback(f"\n[8/8] ファイルを保存中...")
        callback(f"  出力先: {self.output_path}")
        
        try:
            writer.template_doc.save(self.output_path)
            callback(f"  ✓ ファイルを保存しました")
        except PermissionError:
            callback(f"  ✗ エラー: 出力ファイルへの書き込み権限がありません: {self.output_path}")
            callback("\n" + "=" * 60)
            callback("ファイルの保存に失敗しました")
            callback("=" * 60)
            return False
        except OSError as e:
            callback(f"  ✗ エラー: ファイル書き込み中にエラーが発生しました: {str(e)}")
            callback("\n" + "=" * 60)
            callback("ファイルの保存に失敗しました")
            callback("=" * 60)
            return False
        except Exception as e:
            callback(f"  ✗ エラー: {str(e)}")
            callback("\n" + "=" * 60)
            callback("ファイルの保存に失敗しました")
            callback("=" * 60)
            return False
        
        # 完了メッセージと統計情報のサマリー
        callback("\n" + "=" * 60)
        callback("処理が完了しました！")
        callback("=" * 60)
        callback(f"\n【処理結果サマリー】")
        callback(f"  検出ファイル数: {total_files_detected}件")
        callback(f"  処理成功: {success_count}件")
        callback(f"  処理失敗: {error_count}件")
        callback(f"  アンソロジー収録作品数: {len(sorted_manuscripts)}件")
        callback(f"\n【出力ファイル】")
        callback(f"  {os.path.abspath(self.output_path)}")
        callback("\n" + "=" * 60)
        return True
    
    def generate(self):
        """
        アンソロジー生成の全処理を実行する
        
        処理フロー:
        1. FileScannerでファイルを検出
        2. 各ファイルをManuscriptProcessorで処理
        3. ManuscriptSorterでソート
        4. AnthologyWriterで結合・出力
        
        各ステップの進捗メッセージを標準出力に表示する
        """
        # generate_with_callback()を使用し、printをコールバックとして渡す
        return self.generate_with_callback(print)


def main():
    """
    コマンドラインインターフェース
    
    固定パスを使用してアンソロジー生成システムを実行する:
    - 入力ディレクトリ: Input
    - テンプレートファイル: template.docx
    - 出力ファイル: Anthology_Complete.docx
    - アンソロジータイトル: アンソロジータイトル
    """
    # 固定パスの設定
    input_dir = "Input"
    template_path = "template.docx"
    output_path = "Anthology_Complete.docx"
    anthology_title = "タイトル"
    layout = "template"
    
    # AnthologyGeneratorを初期化して実行
    generator = AnthologyGenerator(input_dir, template_path, output_path, anthology_title, layout)
    generator.generate()


if __name__ == "__main__":
    main()
