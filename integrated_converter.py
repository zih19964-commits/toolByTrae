import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image, ImageTk
import pypandoc
import os
import json
import subprocess
import threading
import shutil
import glob as glob_module
import tempfile
import zipfile
from datetime import datetime
from xml.sax.saxutils import escape
try:
    from pdf2docx import Converter
    PDF2DOCX_AVAILABLE = True
except ImportError:
    PDF2DOCX_AVAILABLE = False

try:
    import fitz
    PYMUPDF_AVAILABLE = True
except ImportError:
    PYMUPDF_AVAILABLE = False

CONFIG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")
CONFIG_VERSION = "2.0"
LOG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "converter.log")
DEFAULT_REFERENCE_DOCX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reference.docx")

C = {
    "bg": "#fafafa",
    "surface": "#ffffff",
    "surface_hover": "#f5f5f5",
    "border": "#e5e5e5",
    "border_light": "#f0f0f0",
    "text": "#171717",
    "text_secondary": "#525252",
    "text_muted": "#a3a3a3",
    "primary": "#2563eb",
    "primary_hover": "#1d4ed8",
    "primary_light": "#eff6ff",
    "success": "#059669",
    "success_hover": "#047857",
    "success_light": "#ecfdf5",
    "warning": "#d97706",
    "warning_light": "#fffbeb",
    "error": "#dc2626",
    "error_light": "#fef2f2",
    "accent": "#7c3aed",
}

F = {
    "title": ("Microsoft YaHei UI", 20, "bold"),
    "subtitle": ("Microsoft YaHei UI", 13, "bold"),
    "body": ("Microsoft YaHei UI", 10),
    "body_bold": ("Microsoft YaHei UI", 10, "bold"),
    "small": ("Microsoft YaHei UI", 9),
    "small_bold": ("Microsoft YaHei UI", 9, "bold"),
    "button": ("Microsoft YaHei UI", 10, "bold"),
    "button_large": ("Microsoft YaHei UI", 11, "bold"),
}


def _docx_part_datetime():
    return datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")


def create_reference_docx(output_path, western_font="Times New Roman", east_asian_font="SimSun"):
    """Create a Pandoc reference DOCX with separate western and CJK fonts."""
    created = _docx_part_datetime()
    western_font = escape(western_font, {'"': "&quot;"})
    east_asian_font = escape(east_asian_font, {'"': "&quot;"})
    styles_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="{western_font}" w:hAnsi="{western_font}" w:eastAsia="{east_asian_font}" w:cs="{western_font}"/>
        <w:sz w:val="24"/>
        <w:szCs w:val="24"/>
        <w:lang w:val="en-US" w:eastAsia="zh-CN"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="120" w:line="276" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
    <w:rPr>
      <w:rFonts w:ascii="{western_font}" w:hAnsi="{western_font}" w:eastAsia="{east_asian_font}" w:cs="{western_font}"/>
      <w:sz w:val="24"/>
      <w:szCs w:val="24"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:spacing w:before="0" w:after="240"/></w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="{western_font}" w:hAnsi="{western_font}" w:eastAsia="{east_asian_font}" w:cs="{western_font}"/>
      <w:b/><w:bCs/>
      <w:sz w:val="36"/>
      <w:szCs w:val="36"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle">
    <w:name w:val="Subtitle"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:rPr>
      <w:rFonts w:ascii="{western_font}" w:hAnsi="{western_font}" w:eastAsia="{east_asian_font}" w:cs="{western_font}"/>
      <w:color w:val="666666"/>
      <w:sz w:val="26"/>
      <w:szCs w:val="26"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="Heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:spacing w:before="360" w:after="160"/><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="{western_font}" w:hAnsi="{western_font}" w:eastAsia="{east_asian_font}" w:cs="{western_font}"/>
      <w:b/><w:bCs/>
      <w:sz w:val="32"/>
      <w:szCs w:val="32"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="Heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:spacing w:before="280" w:after="120"/><w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="{western_font}" w:hAnsi="{western_font}" w:eastAsia="{east_asian_font}" w:cs="{western_font}"/>
      <w:b/><w:bCs/>
      <w:sz w:val="28"/>
      <w:szCs w:val="28"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="Heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:spacing w:before="220" w:after="100"/><w:outlineLvl w:val="2"/></w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="{western_font}" w:hAnsi="{western_font}" w:eastAsia="{east_asian_font}" w:cs="{western_font}"/>
      <w:b/><w:bCs/>
      <w:sz w:val="26"/>
      <w:szCs w:val="26"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="BodyText">
    <w:name w:val="Body Text"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:rPr>
      <w:rFonts w:ascii="{western_font}" w:hAnsi="{western_font}" w:eastAsia="{east_asian_font}" w:cs="{western_font}"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="BlockText">
    <w:name w:val="Block Text"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:ind w:left="720" w:right="720"/><w:spacing w:before="120" w:after="120"/></w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="{western_font}" w:hAnsi="{western_font}" w:eastAsia="{east_asian_font}" w:cs="{western_font}"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="SourceCode">
    <w:name w:val="Source Code"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="Microsoft YaHei" w:cs="Consolas"/>
      <w:sz w:val="20"/>
      <w:szCs w:val="20"/>
    </w:rPr>
  </w:style>
  <w:style w:type="character" w:styleId="VerbatimChar">
    <w:name w:val="Verbatim Char"/>
    <w:basedOn w:val="DefaultParagraphFont"/>
    <w:rPr>
      <w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="Microsoft YaHei" w:cs="Consolas"/>
      <w:sz w:val="20"/>
      <w:szCs w:val="20"/>
    </w:rPr>
  </w:style>
  <w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">
    <w:name w:val="Default Paragraph Font"/>
    <w:uiPriority w:val="1"/>
    <w:semiHidden/>
    <w:unhideWhenUsed/>
  </w:style>
  <w:style w:type="character" w:styleId="Hyperlink">
    <w:name w:val="Hyperlink"/>
    <w:basedOn w:val="DefaultParagraphFont"/>
    <w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>
  </w:style>
</w:styles>'''

    files = {
        "[Content_Types].xml": '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>''',
        "_rels/.rels": '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>''',
        "word/_rels/document.xml.rels": '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>''',
        "word/document.xml": '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Markdown Reference Template</w:t></w:r></w:p>
    <w:p><w:r><w:t>English font: Times New Roman; Chinese font: SimSun.</w:t></w:r></w:p>
    <w:sectPr>
      <w:footerReference w:type="default" r:id="rId2"/>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>''',
        "word/footer1.xml": '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr>
      <w:jc w:val="center"/>
    </w:pPr>
    <w:r>
      <w:fldChar w:fldCharType="begin"/>
    </w:r>
    <w:r>
      <w:instrText xml:space="preserve"> PAGE </w:instrText>
    </w:r>
    <w:r>
      <w:fldChar w:fldCharType="separate"/>
    </w:r>
    <w:r>
      <w:t>1</w:t>
    </w:r>
    <w:r>
      <w:fldChar w:fldCharType="end"/>
    </w:r>
  </w:p>
</w:ftr>''',
        "word/styles.xml": styles_xml,
        "docProps/core.xml": f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Markdown Reference Template</dc:title>
  <dc:creator>Integrated Converter</dc:creator>
  <cp:lastModifiedBy>Integrated Converter</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{created}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{created}</dcterms:modified>
</cp:coreProperties>''',
        "docProps/app.xml": '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Integrated Converter</Application>
</Properties>''',
    }

    output_dir = os.path.dirname(output_path)
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as docx:
        for name, content in files.items():
            docx.writestr(name, content)


def _reference_docx_has_page_footer(path):
    try:
        with zipfile.ZipFile(path, "r") as docx:
            names = set(docx.namelist())
            if "word/footer1.xml" not in names:
                return False
            document_xml = docx.read("word/document.xml").decode("utf-8")
            footer_xml = docx.read("word/footer1.xml").decode("utf-8")
            document_rels = docx.read("word/_rels/document.xml.rels").decode("utf-8")
            return (
                'w:type="default"' in document_xml
                and "relationships/footer" in document_rels
                and " PAGE " in footer_xml
            )
    except Exception:
        return False


def ensure_reference_docx(path=None):
    reference_path = path or DEFAULT_REFERENCE_DOCX
    if not os.path.exists(reference_path) or not _reference_docx_has_page_footer(reference_path):
        create_reference_docx(reference_path)
    return reference_path


class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command, bg_color=None, fg_color=None, 
                 hover_color=None, font=None, width=120, height=36):
        super().__init__(parent, width=width, height=height, 
                        highlightthickness=0, bg=parent.cget("bg"))
        
        self.bg_color = bg_color or C["primary"]
        self.fg_color = fg_color or "#ffffff"
        self.hover_color = hover_color or self.bg_color
        self.command = command
        self.text = text
        self.font = font or F["button"]
        self.is_hovered = False
        
        self.draw_button(self.bg_color)
        
        self.bind("<Enter>", self.on_enter)
        self.bind("<Leave>", self.on_leave)
        self.bind("<Button-1>", self.on_click)
    
    def draw_button(self, color):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        r = 8
        
        self.create_rounded_rect(2, 2, w-2, h-2, r, fill=color, outline="")
        self.create_text(w//2, h//2, text=self.text, fill=self.fg_color, font=self.font)
    
    def create_rounded_rect(self, x1, y1, x2, y2, r, **kwargs):
        points = [x1+r, y1, x2-r, y1, x2, y1, x2, y1+r, x2, y2-r, 
                 x2, y2, x2-r, y2, x1+r, y2, x1, y2, x1, y2-r, 
                 x1, y1+r, x1, y1]
        self.create_polygon(points, smooth=True, **kwargs)
        self.create_arc(x1, y1, x1+2*r, y1+2*r, start=90, extent=90, fill=color, outline="")
        self.create_arc(x2-2*r, y1, x2, y1+2*r, start=0, extent=90, fill=color, outline="")
        self.create_arc(x1, y2-2*r, x1+2*r, y2, start=180, extent=90, fill=color, outline="")
        self.create_arc(x2-2*r, y2-2*r, x2, y2, start=270, extent=90, fill=color, outline="")
    
    def on_enter(self, e):
        self.is_hovered = True
        self.draw_button(self.hover_color)
    
    def on_leave(self, e):
        self.is_hovered = False
        self.draw_button(self.bg_color)
    
    def on_click(self, e):
        if self.command:
            self.command()


class Card(tk.Frame):
    def __init__(self, parent, padx=24, pady=20, bg=None):
        super().__init__(parent, bg=C["surface"], highlightbackground=C["border"], 
                        highlightthickness=1, padx=0, pady=0)
        self.inner = tk.Frame(self, bg=C["surface"], padx=padx, pady=pady)
        self.inner.pack(fill=tk.BOTH, expand=True)


class SettingsDialog:
    def __init__(self, parent, config, save_callback):
        self.config = config
        self.save_callback = save_callback
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title("设置")
        self.dialog.geometry("520x480")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        self.dialog.configure(bg=C["bg"])
        
        header = tk.Frame(self.dialog, bg=C["surface"], height=64)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        
        tk.Label(header, text="设置", font=F["title"], bg=C["surface"], fg=C["text"]
                ).pack(side=tk.LEFT, padx=24, pady=18)
        
        tk.Frame(self.dialog, bg=C["border"], height=1).pack(fill=tk.X)
        
        scroll_canvas = tk.Canvas(self.dialog, bg=C["bg"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.dialog, orient="vertical", command=scroll_canvas.yview)
        content = tk.Frame(scroll_canvas, bg=C["bg"], padx=20, pady=20)
        
        content.bind("<Configure>",
            lambda e: scroll_canvas.configure(scrollregion=scroll_canvas.bbox("all")))
        
        self._settings_canvas_window = scroll_canvas.create_window((0, 0), window=content, anchor="nw")
        scroll_canvas.configure(yscrollcommand=scrollbar.set)
        
        scroll_canvas.bind("<Configure>", 
            lambda e: scroll_canvas.itemconfig(self._settings_canvas_window, width=e.width))
        
        scroll_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        scroll_canvas.bind("<Enter>", lambda e: self._bind_dialog_mousewheel(scroll_canvas))
        scroll_canvas.bind("<Leave>", lambda e: self._unbind_dialog_mousewheel())
        
        card1 = Card(content, padx=20, pady=18)
        card1.pack(fill=tk.X, pady=(0, 12))
        
        tk.Label(card1.inner, text="保存模式", font=F["subtitle"], bg=C["surface"], fg=C["text"]
                ).pack(anchor="w", pady=(0, 14))
        
        self.save_mode_var = tk.StringVar(value=config.get("save_mode", "default"))
        self.save_mode_var.trace_add("write", lambda *_: self._update_mode_cards())
        
        self.mode_cards = {}
        for mode, title, desc in [
            ("default", "默认保存", "转换后直接输出到指定文件夹，同名文件自动添加后缀"),
            ("custom", "自定义保存", "转换后在缓存区，可自定义保存位置和文件名")
        ]:
            frame = tk.Frame(card1.inner, padx=16, pady=12, cursor="hand2",
                           highlightthickness=2, highlightbackground=C["border"])
            frame.pack(fill=tk.X, pady=(0, 8))
            
            header_row = tk.Frame(frame, bg=frame.cget("bg"))
            header_row.pack(fill=tk.X)
            
            indicator = tk.Label(header_row, text="○", font=("Microsoft YaHei UI", 14), 
                               bg=frame.cget("bg"), fg=C["text_muted"])
            indicator.pack(side=tk.LEFT, padx=(0, 8))
            
            title_label = tk.Label(header_row, text=title, font=F["body_bold"],
                                  bg=frame.cget("bg"), fg=C["text"])
            title_label.pack(side=tk.LEFT)
            
            desc_label = tk.Label(frame, text=desc, font=F["small"],
                                 bg=frame.cget("bg"), fg=C["text_secondary"])
            desc_label.pack(anchor="w", pady=(4, 0), padx=(26, 0))
            
            for widget in [frame, header_row, indicator, title_label, desc_label]:
                widget.bind("<Button-1>", lambda e, m=mode: self.save_mode_var.set(m))
            
            self.mode_cards[mode] = {
                "frame": frame, "indicator": indicator, 
                "title": title_label, "desc": desc_label
            }
        
        self._update_mode_cards()
        
        card2 = Card(content, padx=20, pady=18)
        card2.pack(fill=tk.X, pady=(0, 16))
        
        tk.Label(card2.inner, text="LibreOffice 路径（可选）", font=F["subtitle"], 
                bg=C["surface"], fg=C["text"]).pack(anchor="w", pady=(0, 12))
        
        path_frame = tk.Frame(card2.inner, bg=C["bg"])
        path_frame.pack(fill=tk.X)
        
        self.libreoffice_path_var = tk.StringVar(value=config.get("libreoffice_path", ""))
        
        entry = tk.Entry(path_frame, textvariable=self.libreoffice_path_var, font=F["body"],
                        bg=C["surface"], fg=C["text"], insertbackground=C["primary"],
                        relief=tk.FLAT, bd=0)
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=6)
        
        tk.Frame(path_frame, bg=C["border"], width=1).pack(side=tk.LEFT, fill=tk.Y, padx=(10, 10))
        
        browse_btn = tk.Button(path_frame, text="浏览", command=self.browse_libreoffice,
                              font=F["button"], bg=C["surface"], fg=C["text_secondary"],
                              relief=tk.FLAT, bd=1, cursor="hand2", padx=12, pady=6,
                              highlightbackground=C["border"], highlightthickness=1)
        browse_btn.pack(side=tk.RIGHT)

        card3 = Card(content, padx=20, pady=18)
        card3.pack(fill=tk.X, pady=(0, 16))

        tk.Label(card3.inner, text="\u004d\u0061\u0072\u006b\u0064\u006f\u0077\u006e \u8f6c \u0057\u006f\u0072\u0064 \u6a21\u677f", font=F["subtitle"],
                bg=C["surface"], fg=C["text"]).pack(anchor="w", pady=(0, 8))
        tk.Label(card3.inner,
                text="\u9ed8\u8ba4\u4f7f\u7528\u9879\u76ee\u5185\u7684 reference.docx\uff1b\u53ef\u5728 Word \u4e2d\u4fee\u6539\u6b63\u6587\u3001\u6807\u9898\u7b49\u6837\u5f0f\u7684\u4e2d\u6587\u5b57\u4f53\u548c\u897f\u6587\u5b57\u4f53\u3002",
                font=F["small"], bg=C["surface"], fg=C["text_secondary"],
                wraplength=430, justify=tk.LEFT).pack(anchor="w", pady=(0, 12))

        reference_frame = tk.Frame(card3.inner, bg=C["bg"])
        reference_frame.pack(fill=tk.X)

        self.reference_docx_path_var = tk.StringVar(value=config.get("reference_docx_path", ""))

        reference_entry = tk.Entry(reference_frame, textvariable=self.reference_docx_path_var, font=F["body"],
                                  bg=C["surface"], fg=C["text"], insertbackground=C["primary"],
                                  relief=tk.FLAT, bd=0)
        reference_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=6)

        tk.Frame(reference_frame, bg=C["border"], width=1).pack(side=tk.LEFT, fill=tk.Y, padx=(10, 10))

        tk.Button(reference_frame, text="\u6d4f\u89c8", command=self.browse_reference_docx,
                 font=F["button"], bg=C["surface"], fg=C["text_secondary"],
                 relief=tk.FLAT, bd=1, cursor="hand2", padx=12, pady=6,
                 highlightbackground=C["border"], highlightthickness=1).pack(side=tk.RIGHT)

        tk.Button(card3.inner, text="\u751f\u6210\u9ed8\u8ba4\u6a21\u677f", command=self.generate_default_reference_docx,
                 font=F["body"], bg=C["surface"], fg=C["text_secondary"],
                 relief=tk.FLAT, bd=1, cursor="hand2", padx=12, pady=6,
                 highlightbackground=C["border"], highlightthickness=1).pack(anchor="w", pady=(10, 0))
        
        btn_frame = tk.Frame(content, bg=C["bg"])
        btn_frame.pack(fill=tk.X, pady=(8, 0))
        
        tk.Button(btn_frame, text="取消", command=self.dialog.destroy,
                 font=F["button"], bg=C["surface"], fg=C["text_secondary"],
                 relief=tk.FLAT, bd=1, cursor="hand2", padx=24, pady=8,
                 highlightbackground=C["border"], highlightthickness=1
                 ).pack(side=tk.RIGHT, padx=(8, 0))
        
        tk.Button(btn_frame, text="保存设置", command=self.save_settings,
                 font=F["button"], bg=C["primary"], fg="#ffffff",
                 relief=tk.FLAT, bd=1, cursor="hand2", padx=24, pady=8,
                 highlightbackground=C["primary_hover"], highlightthickness=1
                 ).pack(side=tk.RIGHT)
    
    def _update_mode_cards(self):
        selected = self.save_mode_var.get()
        for mode, widgets in self.mode_cards.items():
            if mode == selected:
                bg = C["primary_light"]
                widgets["frame"].config(bg=bg, highlightbackground=C["primary"], highlightthickness=2)
                widgets["indicator"].config(text="●", bg=bg, fg=C["primary"])
                widgets["title"].config(bg=bg, fg=C["primary"])
                widgets["desc"].config(bg=bg)
                for child in widgets["frame"].winfo_children():
                    if isinstance(child, tk.Frame):
                        child.config(bg=bg)
            else:
                bg = C["surface"]
                widgets["frame"].config(bg=bg, highlightbackground=C["border"], highlightthickness=2)
                widgets["indicator"].config(text="○", bg=bg, fg=C["text_muted"])
                widgets["title"].config(bg=bg, fg=C["text"])
                widgets["desc"].config(bg=bg)
                for child in widgets["frame"].winfo_children():
                    if isinstance(child, tk.Frame):
                        child.config(bg=bg)
    
    def _bind_dialog_mousewheel(self, canvas):
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))
        canvas.bind_all("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        canvas.bind_all("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))
    
    def _unbind_dialog_mousewheel(self):
        self.dialog.unbind_all("<MouseWheel>")
        self.dialog.unbind_all("<Button-4>")
        self.dialog.unbind_all("<Button-5>")
    
    def browse_libreoffice(self):
        path = filedialog.askopenfilename(
            title="选择 LibreOffice 可执行文件",
            filetypes=[("可执行文件", "*.exe"), ("所有文件", "*.*")]
        )
        if path:
            self.libreoffice_path_var.set(path)

    def browse_reference_docx(self):
        path = filedialog.askopenfilename(
            title="\u9009\u62e9 reference.docx",
            filetypes=[("Word reference document", "*.docx"), ("All files", "*.*")]
        )
        if path:
            self.reference_docx_path_var.set(path)

    def generate_default_reference_docx(self):
        try:
            ensure_reference_docx(DEFAULT_REFERENCE_DOCX)
            self.reference_docx_path_var.set(DEFAULT_REFERENCE_DOCX)
            messagebox.showinfo("\u6210\u529f", f"\u5df2\u751f\u6210\u6a21\u677f:\n{DEFAULT_REFERENCE_DOCX}")
        except Exception as e:
            messagebox.showerror("\u5931\u8d25", f"\u751f\u6210\u6a21\u677f\u5931\u8d25:\n{e}")
    
    def save_settings(self):
        self.config["save_mode"] = self.save_mode_var.get()
        self.config["libreoffice_path"] = self.libreoffice_path_var.get()
        self.config["reference_docx_path"] = self.reference_docx_path_var.get()
        self.save_callback(self.config)
        self.dialog.destroy()


class OutputFileDialog:
    def __init__(self, parent, converted_files, save_callback):
        self.converted_files = converted_files
        self.save_callback = save_callback
        self.selected_files = []
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title("转换完成")
        self.dialog.geometry("780x520")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        self.dialog.configure(bg=C["bg"])
        
        header = tk.Frame(self.dialog, bg=C["surface"], height=64)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        
        tk.Label(header, text=f"转换完成 - {len(converted_files)} 个文件", 
                font=F["title"], bg=C["surface"], fg=C["text"]
                ).pack(side=tk.LEFT, padx=24, pady=18)
        
        tk.Frame(self.dialog, bg=C["border"], height=1).pack(fill=tk.X)
        
        scroll_canvas = tk.Canvas(self.dialog, bg=C["bg"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.dialog, orient="vertical", command=scroll_canvas.yview)
        main = tk.Frame(scroll_canvas, bg=C["bg"], padx=20, pady=16)
        
        main.bind("<Configure>",
            lambda e: scroll_canvas.configure(scrollregion=scroll_canvas.bbox("all")))
        
        self._output_canvas_window = scroll_canvas.create_window((0, 0), window=main, anchor="nw")
        scroll_canvas.configure(yscrollcommand=scrollbar.set)
        
        scroll_canvas.bind("<Configure>",
            lambda e: scroll_canvas.itemconfig(self._output_canvas_window, width=e.width))
        
        scroll_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        scroll_canvas.bind("<Enter>", lambda e: self._bind_output_mousewheel(scroll_canvas))
        scroll_canvas.bind("<Leave>", lambda e: self._unbind_output_mousewheel())
        
        tk.Label(main, text="请选择要保存的文件:", font=F["body"], bg=C["bg"], fg=C["text_secondary"]
                ).pack(anchor="w", pady=(0, 10))
        
        list_card = Card(main, padx=8, pady=8)
        list_card.pack(fill=tk.BOTH, expand=True, pady=(0, 14))
        
        style = ttk.Style()
        style.configure("Modern.Treeview", background=C["surface"], foreground=C["text"],
                       fieldbackground=C["surface"], borderwidth=0, font=F["body"])
        style.configure("Modern.Treeview.Heading", background=C["bg"], foreground=C["text_secondary"],
                       borderwidth=0, font=F["small_bold"])
        style.map("Modern.Treeview", background=[("selected", C["primary"])],
                 foreground=[("selected", "#ffffff")])
        
        columns = ("select", "original", "output", "size")
        self.tree = ttk.Treeview(list_card.inner, columns=columns, show="headings", 
                                height=12, style="Modern.Treeview")
        
        self.tree.heading("select", text="选择")
        self.tree.heading("original", text="原始文件")
        self.tree.heading("output", text="输出文件名")
        self.tree.heading("size", text="大小")
        
        self.tree.column("select", width=60, anchor="center")
        self.tree.column("original", width=200)
        self.tree.column("output", width=260)
        self.tree.column("size", width=90, anchor="center")
        
        scrollbar = ttk.Scrollbar(list_card.inner, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        for i, file_info in enumerate(converted_files):
            self.tree.insert("", "end", values=("✓", file_info["original_name"],
                                               file_info["output_name"], file_info["size"]), tags=(i,))
        
        self.tree.tag_configure("selected", background=C["primary"], foreground="#ffffff")
        self.tree.bind("<Double-1>", self.toggle_selection)
        
        btn_frame = tk.Frame(main, bg=C["bg"])
        btn_frame.pack(fill=tk.X)
        
        for text, cmd in [("全选", self.select_all), ("取消全选", self.deselect_all)]:
            tk.Button(btn_frame, text=text, command=cmd, font=F["body"], bg=C["surface"],
                     fg=C["text_secondary"], relief=tk.FLAT, bd=1, cursor="hand2",
                     padx=16, pady=6, highlightbackground=C["border"],
                     highlightthickness=1).pack(side=tk.LEFT, padx=(0, 8))
        
        tk.Button(btn_frame, text="取消", command=self.cancel, font=F["button"],
                 bg=C["surface"], fg=C["text_secondary"], relief=tk.FLAT, bd=1,
                 cursor="hand2", padx=20, pady=7, highlightbackground=C["border"],
                 highlightthickness=1).pack(side=tk.RIGHT, padx=(8, 0))
        
        tk.Button(btn_frame, text="保存选中文件", command=self.save_selected, font=F["button"],
                 bg=C["success"], fg="#ffffff", relief=tk.FLAT, bd=1, cursor="hand2",
                 padx=20, pady=7, highlightbackground=C["success_hover"],
                 highlightthickness=1).pack(side=tk.RIGHT)
    
    def _bind_output_mousewheel(self, canvas):
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))
        canvas.bind_all("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        canvas.bind_all("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))
    
    def _unbind_output_mousewheel(self):
        self.dialog.unbind_all("<MouseWheel>")
        self.dialog.unbind_all("<Button-4>")
        self.dialog.unbind_all("<Button-5>")
    
    def toggle_selection(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            values = list(self.tree.item(item, "values"))
            values[0] = "" if values[0] == "✓" else "✓"
            self.tree.item(item, values=values)
            self.tree.item(item, tags=("selected",) if values[0] == "✓" else ())
    
    def select_all(self):
        for item in self.tree.get_children():
            self.tree.item(item, values=("✓", *list(self.tree.item(item, "values")[1:])))
            self.tree.item(item, tags=("selected",))
    
    def deselect_all(self):
        for item in self.tree.get_children():
            self.tree.item(item, values=("", *list(self.tree.item(item, "values")[1:])))
            self.tree.item(item, tags=())
    
    def save_selected(self):
        self.selected_files = []
        for item in self.tree.get_children():
            if self.tree.item(item, "values")[0] == "✓":
                idx = int(self.tree.item(item, "tags")[0])
                self.selected_files.append(self.converted_files[idx])
        
        if not self.selected_files:
            messagebox.showwarning("提示", "请至少选择一个文件！")
            return
        
        self.save_callback(self.selected_files)
        self.dialog.destroy()
    
    def cancel(self):
        self.selected_files = []
        self.dialog.destroy()


class IntegratedConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("万能格式转换工具")
        self.root.geometry("880x720")
        self.root.configure(bg=C["bg"])
        
        self.config = self.load_config()
        self.input_files = []
        self.output_folder = self.config.get("last_output_folder", None)
        self.converted_files = []
        self.temp_dir = None
        self.file_list_updaters = {}
        
        self._setup_style()
        
        header = tk.Frame(root, bg=C["surface"], height=90)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        
        tk.Label(header, text="万能格式转换工具", font=F["title"], bg=C["surface"], fg=C["text"]
                ).pack(side=tk.LEFT, padx=28, pady=20)
        
        tk.Button(header, text="⚙ 设置", command=self.open_settings, font=F["button"],
                 bg=C["surface"], fg=C["text_secondary"], relief=tk.FLAT, bd=1,
                 cursor="hand2", padx=18, pady=10, highlightbackground=C["border"],
                 highlightthickness=1).pack(side=tk.RIGHT, padx=24, pady=18)
        
        tk.Frame(root, bg=C["border"], height=1).pack(fill=tk.X)
        
        mode_card = Card(root, padx=24, pady=18)
        mode_card.pack(fill=tk.X, padx=20, pady=(16, 12))
        
        tk.Label(mode_card.inner, text="选择转换模式", font=F["subtitle"], 
                bg=C["surface"], fg=C["text"]).pack(anchor="w", pady=(0, 14))
        
        self.mode_var = tk.StringVar(value="image")
        mode_frame = tk.Frame(mode_card.inner, bg=C["surface"])
        mode_frame.pack(fill=tk.X)
        
        self.mode_btns = {}
        modes = [("image", "图片转换"), ("document", "文档转换"), ("pdf", "PDF转换")]
        
        for idx, (key, label) in enumerate(modes):
            btn = tk.Button(mode_frame, text=label, command=lambda k=key: self._set_mode(k),
                          font=F["button"], relief=tk.FLAT, bd=0, cursor="hand2",
                          padx=20, pady=8)
            btn.pack(side=tk.LEFT, padx=(0, 0), fill=tk.X, expand=True)
            self.mode_btns[key] = btn
            
            if idx < len(modes) - 1:
                sep = tk.Frame(mode_frame, bg=C["border"], width=1)
                sep.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 0), pady=6)
        
        self.content_canvas = tk.Canvas(root, bg=C["bg"], highlightthickness=0)
        self.content_scrollbar = ttk.Scrollbar(root, orient="vertical", command=self.content_canvas.yview)
        self.content_frame = tk.Frame(self.content_canvas, bg=C["bg"], padx=20, pady=12)
        
        self.content_frame.bind("<Configure>",
            lambda e: self.content_canvas.configure(scrollregion=self.content_canvas.bbox("all")))
        
        self.content_canvas_window = self.content_canvas.create_window((0, 0), window=self.content_frame, anchor="nw")
        self.content_canvas.configure(yscrollcommand=self.content_scrollbar.set)
        
        self.content_canvas.bind("<Configure>", self._on_content_canvas_resize)
        
        self.content_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.content_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.content_canvas.bind("<Enter>", lambda e: self._bind_mousewheel(self.content_canvas))
        self.content_canvas.bind("<Leave>", lambda e: self._unbind_mousewheel())
        
        status_bar = tk.Frame(root, bg=C["surface"], height=36)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)
        
        tk.Frame(root, bg=C["border"], height=1).pack(fill=tk.X, side=tk.BOTTOM)
        
        self.status_label = tk.Label(status_bar, text="准备就绪", font=F["small"],
                                    bg=C["surface"], fg=C["success"])
        self.status_label.pack(side=tk.LEFT, padx=24, pady=8)
        
        self._update_mode_buttons()
        self.switch_mode()
    
    def _on_content_canvas_resize(self, event):
        self.content_canvas.itemconfig(self.content_canvas_window, width=event.width)
    
    def _bind_mousewheel(self, canvas):
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))
        canvas.bind_all("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        canvas.bind_all("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))
    
    def _unbind_mousewheel(self):
        self.content_canvas.unbind_all("<MouseWheel>")
        self.content_canvas.unbind_all("<Button-4>")
        self.content_canvas.unbind_all("<Button-5>")
    
    def _setup_style(self):
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("TProgressbar", troughcolor=C["bg"], background=C["primary"],
                       borderwidth=0, thickness=6)
        style.configure("TCombobox", fieldbackground=C["surface"], background=C["surface"],
                       foreground=C["text"], borderwidth=1, bordercolor=C["border"],
                       font=F["body"], padding=4)
        style.map("TCombobox", fieldbackground=[("readonly", C["surface"])],
                 selectbackground=[("readonly", C["surface"])],
                 selectforeground=[("readonly", C["text"])])
    
    def _set_mode(self, mode):
        self.mode_var.set(mode)
        self._update_mode_buttons()
        self.switch_mode()
    
    def _update_mode_buttons(self):
        mode = self.mode_var.get()
        for key, btn in self.mode_btns.items():
            if key == mode:
                btn.config(bg=C["primary"], fg="#ffffff")
            else:
                btn.config(bg=C["surface"], fg=C["text_secondary"])
    
    def load_config(self):
        default_config = {
            "version": CONFIG_VERSION, "last_input_folder": "", "last_output_folder": "",
            "libreoffice_path": "", "save_mode": "default", "reference_docx_path": ""
        }
        
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    loaded_config = json.load(f)
                
                loaded_version = loaded_config.get("version", "0.0")
                if self._compare_versions(loaded_version, CONFIG_VERSION) < 0:
                    default_config.update(loaded_config)
                    default_config["version"] = CONFIG_VERSION
                    return default_config
                
                return loaded_config
            except (json.JSONDecodeError, IOError, KeyError):
                backup_path = CONFIG_FILE + f".backup.{datetime.now().strftime('%Y%m%d_%H%M%S')}"
                try:
                    shutil.copy2(CONFIG_FILE, backup_path)
                except Exception:
                    pass
                return default_config
        return default_config
    
    def _compare_versions(self, v1, v2):
        parts1 = [int(x) for x in v1.split(".")]
        parts2 = [int(x) for x in v2.split(".")]
        for p1, p2 in zip(parts1, parts2):
            if p1 < p2: return -1
            if p1 > p2: return 1
        return 0
    
    def save_config(self, config=None):
        try:
            backup_path = CONFIG_FILE + ".backup"
            if os.path.exists(CONFIG_FILE):
                shutil.copy2(CONFIG_FILE, backup_path)
            
            cfg = config if config else self.config
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"保存配置失败: {e}")
    
    def open_settings(self):
        SettingsDialog(self.root, self.config, self.save_config)
    
    def open_folder(self, folder_path):
        if not folder_path or not os.path.exists(folder_path):
            messagebox.showwarning("提示", "文件夹不存在！")
            return
        os.startfile(folder_path)
    
    def find_libreoffice(self):
        custom_path = self.config.get("libreoffice_path", "")
        if custom_path and os.path.exists(custom_path):
            return custom_path
        
        possible_paths = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            r"C:\Program Files\LibreOffice 7\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice 7\program\soffice.exe",
            r"C:\Program Files\LibreOffice 24\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice 24\program\soffice.exe",
        ]
        for path in possible_paths:
            if os.path.exists(path):
                return path
        
        try:
            result = subprocess.run(["where", "soffice"], capture_output=True, text=True, timeout=5)
            if result.returncode == 0:
                paths = result.stdout.strip().split("\n")
                if paths and os.path.exists(paths[0]):
                    return paths[0]
        except Exception:
            pass
        
        import winreg
        try:
            key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\LibreOffice\UNO\InstallPath")
            path, _ = winreg.QueryValueEx(key, "")
            winreg.CloseKey(key)
            soffice_path = os.path.join(path, "soffice.exe")
            if os.path.exists(soffice_path):
                return soffice_path
        except Exception:
            pass
        
        try:
            key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\LibreOffice\UNO\InstallPath")
            path, _ = winreg.QueryValueEx(key, "")
            winreg.CloseKey(key)
            soffice_path = os.path.join(path, "soffice.exe")
            if os.path.exists(soffice_path):
                return soffice_path
        except Exception:
            pass
        
        return None

    def _get_markdown_reference_docx(self):
        configured_path = self.config.get("reference_docx_path", "").strip()
        if configured_path:
            if not os.path.exists(configured_path):
                raise ValueError(f"reference.docx not found: {configured_path}")
            return configured_path
        return ensure_reference_docx(DEFAULT_REFERENCE_DOCX)

    def _get_pandoc_extra_args(self, input_ext, output_ext):
        if output_ext != "docx":
            return []
        if input_ext not in [".md", ".markdown", ".txt"]:
            return []
        reference_docx = self._get_markdown_reference_docx()
        return [f"--reference-doc={reference_docx}"]
    
    def switch_mode(self):
        for widget in self.content_frame.winfo_children():
            widget.destroy()
        
        self.input_files = []
        self.converted_files = []
        self._cleanup_temp()
        
        mode = self.mode_var.get()
        if mode == "image":
            self.setup_image_mode()
        elif mode == "document":
            self.setup_document_mode()
        elif mode == "pdf":
            self.setup_pdf_mode()
    
    def _cleanup_temp(self):
        if self.temp_dir and os.path.exists(self.temp_dir):
            try:
                shutil.rmtree(self.temp_dir)
            except Exception:
                pass
            self.temp_dir = None
    
    def _get_unique_filename(self, output_dir, filename, ext):
        base_name = filename
        counter = 1
        output_path = os.path.join(output_dir, f"{base_name}.{ext}")
        while os.path.exists(output_path):
            output_path = os.path.join(output_dir, f"{base_name}_{counter}.{ext}")
            counter += 1
        return output_path
    
    def _file_list_frame(self, parent):
        frame = tk.Frame(parent, bg=C["bg"], padx=0, pady=0)
        frame.pack(fill=tk.X, pady=(0, 14))

        header_frame = tk.Frame(frame, bg=C["bg"])
        header_frame.pack(fill=tk.X, pady=(0, 6))

        count_label = tk.Label(header_frame, text="未选择文件", font=F["body"],
                               bg=C["bg"], fg=C["text_muted"])
        count_label.pack(side=tk.LEFT)

        canvas = tk.Canvas(frame, bg=C["bg"], highlightthickness=0, height=0)
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
        list_frame = tk.Frame(canvas, bg=C["bg"])

        list_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        canvas_window = canvas.create_window((0, 0), window=list_frame, anchor="nw")

        def _on_canvas_configure(event):
            canvas.itemconfig(canvas_window, width=event.width)
        canvas.bind("<Configure>", _on_canvas_configure)

        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def _bind_canvas_wheel(e):
            canvas.bind_all("<MouseWheel>", _on_mousewheel)

        def _unbind_canvas_wheel(e):
            canvas.unbind_all("<MouseWheel>")
            self._bind_mousewheel(self.content_canvas)

        canvas.bind("<Enter>", _bind_canvas_wheel)
        canvas.bind("<Leave>", _unbind_canvas_wheel)

        def update_files(files):
            for widget in list_frame.winfo_children():
                widget.destroy()

            if not files:
                count_label.config(text="未选择文件", fg=C["text_muted"])
                scrollbar.pack_forget()
                canvas.configure(height=0)
                return

            count_label.config(text=f"已选择 {len(files)} 个文件", fg=C["success"])

            for f in files:
                basename = os.path.basename(f)
                dirname = os.path.dirname(f)
                try:
                    size = self._format_size(os.path.getsize(f))
                except Exception:
                    size = "-"

                ext = os.path.splitext(basename)[1].lower()

                row = tk.Frame(list_frame, bg=C["bg"], padx=4, pady=3)
                row.pack(fill=tk.X, pady=(0, 1))

                name_label = tk.Label(row, text=f"  {basename}", font=F["body_bold"],
                                     bg=C["bg"], fg=C["text"], anchor="w")
                name_label.pack(fill=tk.X)

                info_frame = tk.Frame(row, bg=C["bg"])
                info_frame.pack(fill=tk.X, pady=(2, 0))

                info_text = f"    {size}  ·  {ext[1:].upper()}  ·  {dirname}"
                info_label = tk.Label(info_frame, text=info_text, font=F["small"],
                                     bg=C["bg"], fg=C["text_muted"], anchor="w")
                info_label.pack(fill=tk.X)

            entry_count = len(files)
            h = min(entry_count * 48, 200)
            scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            canvas.configure(height=h)

        return update_files
    
    def _output_section(self, parent, select_cmd, open_cmd):
        card = Card(parent, padx=20, pady=16)
        card.pack(fill=tk.X, pady=(0, 14))
        
        tk.Label(card.inner, text="输出文件夹", font=F["subtitle"], bg=C["surface"], fg=C["text"]
                ).pack(anchor="w", pady=(0, 10))
        
        btn_frame = tk.Frame(card.inner, bg=C["surface"])
        btn_frame.pack(fill=tk.X)
        
        tk.Button(btn_frame, text="选择输出位置", command=select_cmd, font=F["body"],
                 bg=C["surface"], fg=C["text_secondary"], relief=tk.FLAT, bd=1,
                 cursor="hand2", padx=16, pady=6, highlightbackground=C["border"],
                 highlightthickness=1).pack(side=tk.LEFT, padx=(0, 8))
        
        tk.Button(btn_frame, text="打开文件夹", command=open_cmd, font=F["body"],
                 bg=C["surface"], fg=C["text_secondary"], relief=tk.FLAT, bd=1,
                 cursor="hand2", padx=16, pady=6, highlightbackground=C["border"],
                 highlightthickness=1).pack(side=tk.LEFT)
    
    def _save_mode_indicator(self, parent):
        is_custom = self.config.get("save_mode") == "custom"
        text = "自定义保存模式" if is_custom else "默认保存模式"
        color = C["primary"] if is_custom else C["text_muted"]
        
        frame = tk.Frame(parent, bg=C["bg"], padx=14, pady=8)
        frame.pack(fill=tk.X, pady=(0, 14))
        
        tk.Label(frame, text=text, font=F["small_bold"], bg=C["bg"], fg=color, anchor="w"
                ).pack(fill=tk.X)
    
    def _output_label(self, parent):
        if self.output_folder:
            text, color = f"输出位置: {self.output_folder}", C["success"]
        else:
            text, color = "默认：与输入文件同目录", C["text_muted"]
        
        frame = tk.Frame(parent, bg=C["bg"], padx=14, pady=8)
        frame.pack(fill=tk.X, pady=(0, 14))
        
        label = tk.Label(frame, text=text, font=F["small"], bg=C["bg"], fg=color,
                        wraplength=600, anchor="w")
        label.pack(fill=tk.X)
        return label
    
    def _progress(self, parent):
        p = ttk.Progressbar(parent, mode='determinate', style="TProgressbar")
        p.pack(fill=tk.X, pady=(0, 14))
        p.pack_forget()
        return p
    
    def _convert_btn(self, parent, command, text="开始转换"):
        btn = tk.Button(parent, text=text, command=command, font=F["button_large"],
                       bg=C["success"], fg="#ffffff", relief=tk.FLAT, bd=1,
                       cursor="hand2", padx=32, pady=10, highlightbackground=C["success_hover"],
                       highlightthickness=1)
        btn.pack(pady=(8, 14))
        return btn
    
    def _info_box(self, parent, text):
        frame = tk.Frame(parent, bg=C["bg"], padx=16, pady=10)
        frame.pack(fill=tk.X, pady=(8, 0))
        
        tk.Label(frame, text=text, font=F["small"], bg=C["bg"], fg=C["text_secondary"],
                wraplength=600, justify=tk.LEFT).pack(anchor="w")
    
    def setup_image_mode(self):
        tk.Label(self.content_frame, text="图片格式转换", font=F["subtitle"],
                bg=C["bg"], fg=C["text"]).pack(anchor="w", pady=(0, 14))
        
        card = Card(self.content_frame, padx=20, pady=16)
        card.pack(fill=tk.X, pady=(0, 14))
        
        tk.Label(card.inner, text="选择图片文件", font=F["subtitle"], bg=C["surface"], fg=C["text"]
                ).pack(anchor="w", pady=(0, 10))
        
        btn_frame = tk.Frame(card.inner, bg=C["surface"])
        btn_frame.pack(fill=tk.X)
        
        tk.Button(btn_frame, text="浏览图片", command=self.select_image_files, font=F["button"],
                 bg=C["primary"], fg="#ffffff", relief=tk.FLAT, bd=1, cursor="hand2",
                 padx=20, pady=7, highlightbackground=C["primary_hover"],
                 highlightthickness=1).pack(side=tk.LEFT, padx=(0, 8))
        
        tk.Button(btn_frame, text="打开文件夹", 
                 command=lambda: self.open_folder(self._get_last_input_dir()), font=F["body"],
                 bg=C["surface"], fg=C["text_secondary"], relief=tk.FLAT, bd=1, cursor="hand2",
                 padx=16, pady=6, highlightbackground=C["border"],
                 highlightthickness=1).pack(side=tk.LEFT)
        
        self.file_list_updaters['image'] = self._file_list_frame(self.content_frame)
        
        self._output_section(self.content_frame, self.select_output_folder_img,
                           lambda: self.open_folder(self._get_output_dir()))
        
        self._save_mode_indicator(self.content_frame)
        self.img_output_label = self._output_label(self.content_frame)
        
        type_frame = tk.Frame(self.content_frame, bg=C["bg"])
        type_frame.pack(fill=tk.X, pady=(0, 14))
        
        tk.Label(type_frame, text="转换为:", font=F["body"], bg=C["bg"], fg=C["text_secondary"]
                ).pack(side=tk.LEFT)
        
        self.img_convert_type = ttk.Combobox(type_frame, values=["PDF", "JPG", "PNG"],
                                            state="readonly", width=18, font=F["body"])
        self.img_convert_type.set("PDF")
        self.img_convert_type.pack(side=tk.LEFT, padx=(10, 0))
        
        self.img_progress = self._progress(self.content_frame)
        self.img_convert_btn = self._convert_btn(self.content_frame, self.convert_image)
        self._info_box(self.content_frame, "支持格式: JPG, PNG, BMP, GIF → PDF, JPG, PNG")
    
    def setup_document_mode(self):
        tk.Label(self.content_frame, text="文档格式转换", font=F["subtitle"],
                bg=C["bg"], fg=C["text"]).pack(anchor="w", pady=(0, 14))
        
        card = Card(self.content_frame, padx=20, pady=16)
        card.pack(fill=tk.X, pady=(0, 14))
        
        tk.Label(card.inner, text="选择文档文件", font=F["subtitle"], bg=C["surface"], fg=C["text"]
                ).pack(anchor="w", pady=(0, 10))
        
        btn_frame = tk.Frame(card.inner, bg=C["surface"])
        btn_frame.pack(fill=tk.X)
        
        tk.Button(btn_frame, text="浏览文档", command=self.select_doc_files, font=F["button"],
                 bg=C["primary"], fg="#ffffff", relief=tk.FLAT, bd=1, cursor="hand2",
                 padx=20, pady=7, highlightbackground=C["primary_hover"],
                 highlightthickness=1).pack(side=tk.LEFT, padx=(0, 8))
        
        tk.Button(btn_frame, text="打开文件夹",
                 command=lambda: self.open_folder(self._get_last_input_dir()), font=F["body"],
                 bg=C["surface"], fg=C["text_secondary"], relief=tk.FLAT, bd=1, cursor="hand2",
                 padx=16, pady=6, highlightbackground=C["border"],
                 highlightthickness=1).pack(side=tk.LEFT)
        
        self.file_list_updaters['document'] = self._file_list_frame(self.content_frame)
        self._output_section(self.content_frame, self.select_output_folder_doc,
                           lambda: self.open_folder(self._get_output_dir()))
        self._save_mode_indicator(self.content_frame)
        self.doc_output_label = self._output_label(self.content_frame)
        
        type_frame = tk.Frame(self.content_frame, bg=C["bg"])
        type_frame.pack(fill=tk.X, pady=(0, 14))
        
        tk.Label(type_frame, text="转换为:", font=F["body"], bg=C["bg"], fg=C["text_secondary"]
                ).pack(side=tk.LEFT)
        
        self.doc_convert_type = ttk.Combobox(type_frame,
            values=["PDF", "DOCX (Word)", "HTML", "Markdown", "TXT", "EPUB", "RTF", "ODT"],
            state="readonly", width=18, font=F["body"])
        self.doc_convert_type.set("PDF")
        self.doc_convert_type.pack(side=tk.LEFT, padx=(10, 0))
        
        self.doc_progress = self._progress(self.content_frame)
        self.doc_convert_btn = self._convert_btn(self.content_frame, self.convert_document)
        self._info_box(self.content_frame, "支持: DOCX, HTML, MD, TXT, RTF, ODT, EPUB ↔ PDF, DOCX, HTML, Markdown, TXT, EPUB, RTF, ODT")
    
    def setup_pdf_mode(self):
        tk.Label(self.content_frame, text="PDF 格式转换", font=F["subtitle"],
                bg=C["bg"], fg=C["text"]).pack(anchor="w", pady=(0, 14))
        
        libreoffice_available = self.find_libreoffice() is not None
        
        if not PDF2DOCX_AVAILABLE and not libreoffice_available and not PYMUPDF_AVAILABLE:
            card = Card(self.content_frame, padx=20, pady=16)
            card.pack(fill=tk.X, pady=(0, 14))
            
            tk.Label(card.inner, text="未找到可用的转换方式！", font=F["subtitle"],
                    bg=C["surface"], fg=C["warning"]).pack(anchor="w", pady=(0, 6))
            tk.Label(card.inner, text="请安装 LibreOffice 或运行: pip install pdf2docx PyMuPDF",
                    font=F["body"], bg=C["surface"], fg=C["text_secondary"]).pack(anchor="w")
            return
        
        card = Card(self.content_frame, padx=20, pady=16)
        card.pack(fill=tk.X, pady=(0, 14))
        
        tk.Label(card.inner, text="转换方式", font=F["subtitle"], bg=C["surface"], fg=C["text"]
                ).pack(anchor="w", pady=(0, 10))
        
        method_options = []
        if libreoffice_available: method_options.append("LibreOffice")
        if PDF2DOCX_AVAILABLE: method_options.append("pdf2docx")
        if PYMUPDF_AVAILABLE: method_options.append("PyMuPDF")
        
        self.pdf_method = ttk.Combobox(card.inner, values=method_options, state="readonly",
                                      font=F["body"], width=16)
        if method_options: self.pdf_method.current(0)
        self.pdf_method.pack(anchor="w")
        
        card2 = Card(self.content_frame, padx=20, pady=16)
        card2.pack(fill=tk.X, pady=(0, 14))
        
        tk.Label(card2.inner, text="选择 PDF 文件", font=F["subtitle"], bg=C["surface"], fg=C["text"]
                ).pack(anchor="w", pady=(0, 10))
        
        btn_frame = tk.Frame(card2.inner, bg=C["surface"])
        btn_frame.pack(fill=tk.X)
        
        tk.Button(btn_frame, text="浏览 PDF", command=self.select_pdf_files, font=F["button"],
                 bg=C["primary"], fg="#ffffff", relief=tk.FLAT, bd=1, cursor="hand2",
                 padx=20, pady=7, highlightbackground=C["primary_hover"],
                 highlightthickness=1).pack(side=tk.LEFT, padx=(0, 8))
        
        tk.Button(btn_frame, text="打开文件夹",
                 command=lambda: self.open_folder(self._get_last_input_dir()), font=F["body"],
                 bg=C["surface"], fg=C["text_secondary"], relief=tk.FLAT, bd=1, cursor="hand2",
                 padx=16, pady=6, highlightbackground=C["border"],
                 highlightthickness=1).pack(side=tk.LEFT)
        
        self.file_list_updaters['pdf'] = self._file_list_frame(self.content_frame)
        self._output_section(self.content_frame, self.select_output_folder_pdf,
                           lambda: self.open_folder(self._get_output_dir()))
        self._save_mode_indicator(self.content_frame)
        self.pdf_output_label = self._output_label(self.content_frame)
        
        type_frame = tk.Frame(self.content_frame, bg=C["bg"])
        type_frame.pack(fill=tk.X, pady=(0, 14))
        
        tk.Label(type_frame, text="转换为:", font=F["body"], bg=C["bg"], fg=C["text_secondary"]
                ).pack(side=tk.LEFT)
        
        self.pdf_convert_type = ttk.Combobox(type_frame, values=["DOCX (Word)", "TXT"],
                                            state="readonly", font=F["body"], width=18)
        self.pdf_convert_type.current(0)
        self.pdf_convert_type.pack(side=tk.LEFT, padx=(10, 0))
        
        self.pdf_progress = self._progress(self.content_frame)
        self.pdf_convert_btn = self._convert_btn(self.content_frame, self.convert_pdf)
        self._info_box(self.content_frame, "支持: PDF → DOCX (Word), TXT\n可选: LibreOffice, pdf2docx, PyMuPDF")
    
    def _get_last_input_dir(self):
        if self.input_files:
            return os.path.dirname(self.input_files[0])
        last_dir = self.config.get("last_input_folder", "")
        if last_dir and os.path.exists(last_dir):
            return last_dir
        return os.path.expanduser("~")
    
    def _get_output_dir(self):
        if self.output_folder:
            return self.output_folder
        if self.input_files:
            return os.path.dirname(self.input_files[0])
        return self.config.get("last_output_folder", os.path.expanduser("~"))
    
    def select_image_files(self):
        files = filedialog.askopenfilenames(title="选择图片（可多选）",
            initialdir=self._get_last_input_dir(),
            filetypes=[("图片文件", "*.jpg *.jpeg *.png *.bmp *.gif"), ("所有文件", "*.*")])
        
        if files:
            self.input_files = list(files)
            self.file_list_updaters['image'](self.input_files)
            self.config["last_input_folder"] = os.path.dirname(self.input_files[0])
            self.save_config()
    
    def select_doc_files(self):
        files = filedialog.askopenfilenames(title="选择文档（可多选）",
            initialdir=self._get_last_input_dir(),
            filetypes=[("所有支持的文件", "*.docx *.html *.md *.txt *.rtf *.odt *.epub"),
                      ("Word 文档", "*.docx"), ("网页文件", "*.html *.htm"),
                      ("Markdown", "*.md"), ("文本文件", "*.txt"), ("所有文件", "*.*")])
        
        if files:
            self.input_files = list(files)
            self.file_list_updaters['document'](self.input_files)
            self.config["last_input_folder"] = os.path.dirname(self.input_files[0])
            self.save_config()
    
    def select_pdf_files(self):
        files = filedialog.askopenfilenames(title="选择 PDF（可多选）",
            initialdir=self._get_last_input_dir(),
            filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")])
        
        if files:
            self.input_files = list(files)
            self.file_list_updaters['pdf'](self.input_files)
            self.config["last_input_folder"] = os.path.dirname(self.input_files[0])
            self.save_config()
    
    def select_output_folder_img(self):
        folder = filedialog.askdirectory(title="选择输出文件夹",
                                        initialdir=self.output_folder or os.path.expanduser("~"))
        if folder:
            self.output_folder = folder
            self.img_output_label.config(text=f"输出位置: {folder}", fg=C["success"])
            self.config["last_output_folder"] = folder
            self.save_config()
    
    def select_output_folder_doc(self):
        folder = filedialog.askdirectory(title="选择输出文件夹",
                                        initialdir=self.output_folder or os.path.expanduser("~"))
        if folder:
            self.output_folder = folder
            self.doc_output_label.config(text=f"输出位置: {folder}", fg=C["success"])
            self.config["last_output_folder"] = folder
            self.save_config()
    
    def select_output_folder_pdf(self):
        folder = filedialog.askdirectory(title="选择输出文件夹",
                                        initialdir=self.output_folder or os.path.expanduser("~"))
        if folder:
            self.output_folder = folder
            self.pdf_output_label.config(text=f"输出位置: {folder}", fg=C["success"])
            self.config["last_output_folder"] = folder
            self.save_config()
    
    def convert_image(self):
        if not self.input_files:
            messagebox.showwarning("提示", "请先选择图片！")
            return
        
        self._cleanup_temp()
        self.img_progress.pack(fill=tk.X, pady=(0, 14))
        self.img_progress['value'] = 0
        
        threading.Thread(target=self._convert_image_thread, daemon=True).start()
    
    def _convert_image_thread(self):
        output_type = self.img_convert_type.get()
        total = len(self.input_files)
        success_count = error_count = 0
        errors = []
        converted_files = []
        
        save_mode = self.config.get("save_mode", "default")
        output_dir = tempfile.mkdtemp(prefix="converter_") if save_mode == "custom" else \
                    (self.output_folder if self.output_folder else os.path.dirname(self.input_files[0]))
        
        if save_mode == "custom":
            self.temp_dir = output_dir
        
        for i, input_file in enumerate(self.input_files):
            try:
                filename = os.path.splitext(os.path.basename(input_file))[0]
                img = Image.open(input_file)
                
                if img.mode == 'RGBA' and output_type in ['PDF', 'JPG']:
                    background = Image.new('RGB', img.size, (255, 255, 255))
                    background.paste(img, mask=img.split()[3])
                    img = background
                elif img.mode != 'RGB' and output_type == 'PDF':
                    img = img.convert('RGB')
                
                output_ext = {"PDF": "pdf", "JPG": "jpg"}.get(output_type, "png")
                output_path = self._get_unique_filename(output_dir, filename, output_ext) if save_mode == "default" else \
                             os.path.join(output_dir, f"{filename}.{output_ext}")
                
                if output_type == 'PDF':
                    img.save(output_path, 'PDF', resolution=100.0)
                elif output_type == 'JPG':
                    img.save(output_path, 'JPEG', quality=95)
                else:
                    img.save(output_path, 'PNG')
                
                converted_files.append({
                    "temp_path": output_path, "original_name": os.path.basename(input_file),
                    "output_name": f"{filename}.{output_ext}", "output_ext": output_ext,
                    "size": self._format_size(os.path.getsize(output_path))
                })
                success_count += 1
            except FileNotFoundError:
                errors.append(f"{os.path.basename(input_file)}: 文件不存在")
                error_count += 1
            except PermissionError:
                errors.append(f"{os.path.basename(input_file)}: 权限不足")
                error_count += 1
            except Exception as e:
                errors.append(f"{os.path.basename(input_file)}: {str(e)}")
                error_count += 1
            
            self.root.after(0, self._update_progress, self.img_progress, ((i + 1) / total) * 100)
        
        self.root.after(0, self._convert_image_complete, success_count, error_count, errors, converted_files)
    
    def _convert_image_complete(self, success_count, error_count, errors, converted_files):
        self.img_progress.pack_forget()
        self.converted_files = converted_files
        
        if error_count > 0:
            error_msg = f"转换完成！\n\n成功: {success_count} 个\n失败: {error_count} 个\n\n错误详情:\n" + "\n".join(errors[:5])
            if len(errors) > 5:
                error_msg += f"\n... 还有 {len(errors) - 5} 个错误"
            messagebox.showwarning("部分失败", error_msg)
            self.status_label.config(text=f"部分失败 ({error_count} 个)", fg=C["warning"])
        
        if success_count > 0:
            if self.config.get("save_mode") == "custom":
                self._show_output_file_dialog(converted_files, "image")
            else:
                messagebox.showinfo("成功", f"转换完成！\n\n成功: {success_count} 个文件\n\n文件已保存至:\n{self.output_folder if self.output_folder else os.path.dirname(self.input_files[0])}")
                self.status_label.config(text="转换成功", fg=C["success"])
    
    def convert_document(self):
        if not self.input_files:
            messagebox.showwarning("提示", "请先选择文档！")
            return
        
        for input_file in self.input_files:
            if os.path.splitext(input_file)[1].lower() == ".pdf":
                messagebox.showwarning("提示", "PDF 文件不支持作为输入格式！")
                return
        
        self._cleanup_temp()
        self.doc_progress.pack(fill=tk.X, pady=(0, 14))
        self.doc_progress['value'] = 0
        
        threading.Thread(target=self._convert_document_thread, daemon=True).start()
    
    def _convert_document_thread(self):
        output_type = self.doc_convert_type.get()
        total = len(self.input_files)
        success_count = error_count = 0
        errors = []
        converted_files = []
        
        ext_map = {"PDF": "pdf", "DOCX (Word)": "docx", "HTML": "html", "Markdown": "md",
                  "TXT": "txt", "EPUB": "epub", "RTF": "rtf", "ODT": "odt"}
        output_ext = ext_map[output_type]
        
        input_ext_map = {".docx": "docx", ".html": "html", ".htm": "html", ".md": "markdown",
                        ".txt": "markdown", ".rtf": "rtf", ".odt": "odt", ".epub": "epub"}
        
        save_mode = self.config.get("save_mode", "default")
        output_dir = tempfile.mkdtemp(prefix="converter_") if save_mode == "custom" else \
                    (self.output_folder if self.output_folder else os.path.dirname(self.input_files[0]))
        
        if save_mode == "custom":
            self.temp_dir = output_dir
        
        for i, input_file in enumerate(self.input_files):
            try:
                filename = os.path.splitext(os.path.basename(input_file))[0]
                output_path = self._get_unique_filename(output_dir, filename, output_ext) if save_mode == "default" else \
                             os.path.join(output_dir, f"{filename}.{output_ext}")
                
                input_ext = os.path.splitext(input_file)[1].lower()
                input_format = input_ext_map.get(input_ext)
                extra_args = self._get_pandoc_extra_args(input_ext, output_ext)
                
                if input_format:
                    pypandoc.convert_file(input_file, output_ext, outputfile=output_path,
                                          format=input_format, extra_args=extra_args)
                else:
                    pypandoc.convert_file(input_file, output_ext, outputfile=output_path,
                                          extra_args=extra_args)
                
                converted_files.append({
                    "temp_path": output_path, "original_name": os.path.basename(input_file),
                    "output_name": f"{filename}.{output_ext}", "output_ext": output_ext,
                    "size": self._format_size(os.path.getsize(output_path))
                })
                success_count += 1
            except FileNotFoundError:
                errors.append(f"{os.path.basename(input_file)}: 文件不存在")
                error_count += 1
            except PermissionError:
                errors.append(f"{os.path.basename(input_file)}: 权限不足")
                error_count += 1
            except RuntimeError as e:
                errors.append(f"{os.path.basename(input_file)}: {'Pandoc 未安装' if 'pandoc' in str(e).lower() else '格式不支持'}")
                error_count += 1
            except Exception as e:
                errors.append(f"{os.path.basename(input_file)}: {str(e)}")
                error_count += 1
            
            self.root.after(0, self._update_progress, self.doc_progress, ((i + 1) / total) * 100)
        
        self.root.after(0, self._convert_document_complete, success_count, error_count, errors, converted_files)
    
    def _convert_document_complete(self, success_count, error_count, errors, converted_files):
        self.doc_progress.pack_forget()
        self.converted_files = converted_files
        
        if error_count > 0:
            error_msg = f"转换完成！\n\n成功: {success_count} 个\n失败: {error_count} 个\n\n错误详情:\n" + "\n".join(errors[:5])
            if len(errors) > 5:
                error_msg += f"\n... 还有 {len(errors) - 5} 个错误"
            messagebox.showwarning("部分失败", error_msg)
            self.status_label.config(text=f"部分失败 ({error_count} 个)", fg=C["warning"])
        
        if success_count > 0:
            if self.config.get("save_mode") == "custom":
                self._show_output_file_dialog(converted_files, "document")
            else:
                messagebox.showinfo("成功", f"转换完成！\n\n成功: {success_count} 个文件\n\n文件已保存至:\n{self.output_folder if self.output_folder else os.path.dirname(self.input_files[0])}")
                self.status_label.config(text="转换成功", fg=C["success"])
    
    def convert_pdf(self):
        if not self.input_files:
            messagebox.showwarning("提示", "请先选择 PDF 文件！")
            return
        
        self._cleanup_temp()
        self.pdf_progress.pack(fill=tk.X, pady=(0, 14))
        self.pdf_progress['value'] = 0
        
        threading.Thread(target=self._convert_pdf_thread, daemon=True).start()
    
    def _convert_pdf_thread(self):
        output_type = self.pdf_convert_type.get()
        method = self.pdf_method.get()
        total = len(self.input_files)
        success_count = error_count = 0
        errors = []
        converted_files = []
        
        save_mode = self.config.get("save_mode", "default")
        output_dir = tempfile.mkdtemp(prefix="converter_") if save_mode == "custom" else \
                    (self.output_folder if self.output_folder else os.path.dirname(self.input_files[0]))
        
        if save_mode == "custom":
            self.temp_dir = output_dir
        
        for i, input_file in enumerate(self.input_files):
            try:
                filename = os.path.splitext(os.path.basename(input_file))[0]
                output_path = None
                
                if method == "LibreOffice":
                    libreoffice_path = self.find_libreoffice()
                    if not libreoffice_path:
                        self._log(f"LibreOffice 未找到")
                        raise FileNotFoundError("未找到 LibreOffice")
                    
                    self._log(f"=== LibreOffice 转换开始 ===")
                    self._log(f"输入文件: {input_file}")
                    self._log(f"输入文件大小: {self._format_size(os.path.getsize(input_file))}")
                    self._log(f"LibreOffice 路径: {libreoffice_path}")
                    self._log(f"LibreOffice 路径存在: {os.path.exists(libreoffice_path)}")
                    
                    output_ext = {"DOCX (Word)": "docx", "TXT": "txt"}.get(output_type, "docx")
                    
                    lo_prog_dir = os.path.dirname(libreoffice_path)
                    self._log(f"工作目录: {lo_prog_dir}")

                    env = os.environ.copy()
                    for key in ["PYTHONHOME", "PYTHONPATH", "PYTHONSTARTUP", "VIRTUAL_ENV",
                               "_OLD_VIRTUAL_PATH", "CONDA_PREFIX", "CONDA_DEFAULT_ENV",
                               "CONDA_PROMPT_MODIFIER", "CONDA_PYTHON_EXE",
                               "VSCODE_PYTHON_AUTOACTIVATE_GUARD", "PYTHON_BASIC_REPL"]:
                        if key in env:
                            self._log(f"清除环境变量: {key}={env[key][:60]}")
                            env.pop(key, None)

                    input_file_win = input_file.replace("/", "\\")
                    output_dir_win = output_dir.replace("/", "\\")

                    user_profile_dir = os.path.join(tempfile.gettempdir(), "libreoffice_converter_profile")
                    os.makedirs(user_profile_dir, exist_ok=True)
                    user_profile_url = "file:///" + user_profile_dir.replace("\\", "/")

                    cmd = [
                        libreoffice_path,
                        "--headless",
                        "--norestore",
                        "--nofirststartwizard",
                        "--nolockcheck",
                        f"-env:UserInstallation={user_profile_url}",
                        "--convert-to", output_ext,
                        "--outdir", output_dir_win,
                        input_file_win,
                    ]
                    self._log(f"执行命令: {' '.join(cmd)}")
                    self._log(f"工作目录(cwd): {lo_prog_dir}")
                    self._log(f"临时用户配置: {user_profile_url}")
                    
                    result = subprocess.run(
                        cmd, timeout=180, env=env, cwd=lo_prog_dir,
                        capture_output=True, text=True,
                    )

                    self._log(f"返回码: {result.returncode}")
                    if result.stdout:
                        self._log(f"stdout: {result.stdout.strip()}")
                    if result.stderr:
                        self._log(f"stderr: {result.stderr.strip()}")

                    if result.returncode != 0:
                        self._log(f"转换失败: 返回码 {result.returncode}")
                        raise Exception(f"LibreOffice 转换失败 (返回码 {result.returncode})，请查看 converter.log 了解详情")
                    
                    actual_output = os.path.join(output_dir, f"{filename}.{output_ext}")
                    self._log(f"期望输出: {actual_output}")
                    self._log(f"输出文件存在: {os.path.exists(actual_output)}")
                    if not os.path.exists(actual_output):
                        dir_contents = os.listdir(output_dir) if os.path.exists(output_dir) else []
                        self._log(f"输出目录内容: {dir_contents}")
                        raise Exception(f"LibreOffice 未生成输出文件，请检查 LibreOffice 安装或尝试其他转换方式")
                    
                    output_path = actual_output
                    self._log(f"转换成功: {output_path} ({self._format_size(os.path.getsize(output_path))})")
                
                elif method == "pdf2docx":
                    output_ext = "docx" if output_type == "DOCX (Word)" else "txt"
                    output_path = self._get_unique_filename(output_dir, filename, output_ext) if save_mode == "default" else \
                                 os.path.join(output_dir, f"{filename}.{output_ext}")
                    
                    if output_type == "DOCX (Word)":
                        cv = Converter(input_file)
                        cv.convert(output_path, start=0, end=None)
                        cv.close()
                    elif PYMUPDF_AVAILABLE:
                        doc = fitz.open(input_file)
                        text = "".join(page.get_text() for page in doc)
                        with open(output_path, "w", encoding="utf-8") as f:
                            f.write(text)
                    else:
                        raise ImportError("PyMuPDF 未安装")
                
                elif method == "PyMuPDF":
                    if output_type == "TXT":
                        output_ext = "txt"
                        output_path = self._get_unique_filename(output_dir, filename, output_ext) if save_mode == "default" else \
                                     os.path.join(output_dir, f"{filename}.{output_ext}")
                        
                        doc = fitz.open(input_file)
                        text = "".join(page.get_text() for page in doc)
                        with open(output_path, "w", encoding="utf-8") as f:
                            f.write(text)
                    else:
                        raise ValueError("PyMuPDF 仅支持转换为 TXT")
                
                converted_files.append({
                    "temp_path": output_path, "original_name": os.path.basename(input_file),
                    "output_name": f"{filename}.{output_ext}", "output_ext": output_ext,
                    "size": self._format_size(os.path.getsize(output_path))
                })
                success_count += 1
            except FileNotFoundError as e:
                errors.append(f"{os.path.basename(input_file)}: {'LibreOffice 未找到' if 'LibreOffice' in str(e) else '文件不存在'}")
                error_count += 1
            except PermissionError:
                errors.append(f"{os.path.basename(input_file)}: 权限不足")
                error_count += 1
            except subprocess.TimeoutExpired:
                errors.append(f"{os.path.basename(input_file)}: 转换超时")
                error_count += 1
            except ImportError as e:
                errors.append(f"{os.path.basename(input_file)}: {str(e)}")
                error_count += 1
            except Exception as e:
                errors.append(f"{os.path.basename(input_file)}: {str(e)}")
                error_count += 1
            
            self.root.after(0, self._update_progress, self.pdf_progress, ((i + 1) / total) * 100)
        
        self.root.after(0, self._convert_pdf_complete, success_count, error_count, errors, converted_files)
    
    def _convert_pdf_complete(self, success_count, error_count, errors, converted_files):
        self.pdf_progress.pack_forget()
        self.converted_files = converted_files
        
        if error_count > 0:
            error_msg = f"转换完成！\n\n成功: {success_count} 个\n失败: {error_count} 个\n\n错误详情:\n" + "\n".join(errors[:5])
            if len(errors) > 5:
                error_msg += f"\n... 还有 {len(errors) - 5} 个错误"
            messagebox.showwarning("部分失败", error_msg)
            self.status_label.config(text=f"部分失败 ({error_count} 个)", fg=C["warning"])
        
        if success_count > 0:
            if self.config.get("save_mode") == "custom":
                self._show_output_file_dialog(converted_files, "pdf")
            else:
                messagebox.showinfo("成功", f"转换完成！\n\n成功: {success_count} 个文件\n\n文件已保存至:\n{self.output_folder if self.output_folder else os.path.dirname(self.input_files[0])}")
                self.status_label.config(text="转换成功", fg=C["success"])
    
    def _show_output_file_dialog(self, converted_files, mode):
        def on_save_selected(selected_files):
            save_dir = filedialog.askdirectory(title="选择保存位置")
            if not save_dir:
                return
            
            saved_count = 0
            for file_info in selected_files:
                temp_path = file_info["temp_path"]
                if not os.path.exists(temp_path):
                    continue
                
                output_name = file_info["output_name"]
                final_path = os.path.join(save_dir, output_name)
                
                counter = 1
                base_name, ext = os.path.splitext(output_name)
                while os.path.exists(final_path):
                    final_path = os.path.join(save_dir, f"{base_name}_{counter}{ext}")
                    counter += 1
                
                try:
                    shutil.copy2(temp_path, final_path)
                    saved_count += 1
                except Exception as e:
                    print(f"保存文件失败 {output_name}: {e}")
            
            self._cleanup_temp()
            
            if saved_count > 0:
                messagebox.showinfo("成功", f"已保存 {saved_count} 个文件！\n\n保存位置:\n{save_dir}")
                self.status_label.config(text=f"已保存 {saved_count} 个文件", fg=C["success"])
            else:
                messagebox.showwarning("提示", "没有文件被保存！")
                self.status_label.config(text="保存已取消", fg=C["text_muted"])
        
        OutputFileDialog(self.root, converted_files, on_save_selected)
    
    def _format_size(self, size_bytes):
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        return f"{size_bytes / (1024 * 1024):.1f} MB"
    
    def _update_progress(self, progressbar, value):
        progressbar['value'] = value
        self.status_label.config(text=f"正在转换... {int(value)}%", fg=C["primary"])
    
    def _log(self, message):
        try:
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with open(LOG_FILE, "a", encoding="utf-8") as f:
                f.write(f"[{timestamp}] {message}\n")
        except Exception:
            pass


def main():
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    
    root = tk.Tk()
    app = IntegratedConverter(root)
    root.mainloop()


if __name__ == "__main__":
    main()
