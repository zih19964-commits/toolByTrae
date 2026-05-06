
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pypandoc
import os


class PandocConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("Pandoc 万能格式转换")
        self.root.geometry("800x600")
        self.root.configure(bg="#f0f4f8")
        
        # 主容器
        main_frame = tk.Frame(root, bg="#f0f4f8", padx=30, pady=30)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 顶部 - 标题区
        header_frame = tk.Frame(main_frame, bg="#f0f4f8")
        header_frame.pack(fill=tk.X, pady=(0, 30))
        
        # 图标和标题
        title_label = tk.Label(
            header_frame, 
            text="📄 Pandoc 格式转换器", 
            font=("Segoe UI", 24, "bold"), 
            bg="#f0f4f8", 
            fg="#1a365d"
        )
        title_label.pack()
        
        # Pandoc 版本信息
        try:
            version = pypandoc.get_pandoc_version()
            version_label = tk.Label(
                header_frame, 
                text=f"Powered by Pandoc v{version}", 
                font=("Segoe UI", 10), 
                bg="#f0f4f8", 
                fg="#64748b"
            )
            version_label.pack(pady=(5, 0))
        except:
            pass
        
        # 内容区
        content_frame = tk.Frame(main_frame, bg="#ffffff", padx=40, pady=40, relief=tk.FLAT)
        content_frame.pack(fill=tk.BOTH, expand=True)
        
        # 1. 文件选择
        file_frame = tk.Frame(content_frame, bg="#ffffff")
        file_frame.pack(fill=tk.X, pady=(0, 25))
        
        tk.Label(
            file_frame, 
            text="选择文件", 
            font=("Segoe UI", 12, "bold"), 
            bg="#ffffff", 
            fg="#1e293b"
        ).pack(anchor="w")
        
        self.select_btn = tk.Button(
            file_frame,
            text="📁 浏览文件",
            command=self.select_file,
            font=("Segoe UI", 11),
            bg="#2563eb",
            fg="white",
            activebackground="#1d4ed8",
            activeforeground="white",
            relief=tk.FLAT,
            padx=25,
            pady=10,
            cursor="hand2"
        )
        self.select_btn.pack(pady=(10, 0), anchor="w")
        
        # 文件路径显示
        self.file_label = tk.Label(
            file_frame,
            text="未选择文件",
            font=("Segoe UI", 10),
            bg="#f1f5f9",
            fg="#64748b",
            wraplength=700,
            padx=15,
            pady=10,
            anchor="w"
        )
        self.file_label.pack(fill=tk.X, pady=(10, 0))
        
        # 2. 格式选择
        format_frame = tk.Frame(content_frame, bg="#ffffff")
        format_frame.pack(fill=tk.X, pady=(0, 25))
        
        tk.Label(
            format_frame,
            text="目标格式",
            font=("Segoe UI", 12, "bold"),
            bg="#ffffff",
            fg="#1e293b"
        ).pack(anchor="w")
        
        format_inner = tk.Frame(format_frame, bg="#ffffff")
        format_inner.pack(fill=tk.X, pady=(10, 0))
        
        tk.Label(
            format_inner,
            text="转换为:",
            font=("Segoe UI", 11),
            bg="#ffffff",
            fg="#475569"
        ).pack(side=tk.LEFT)
        
        self.convert_type = ttk.Combobox(
            format_inner,
            values=[
                "PDF",
                "DOCX (Word)",
                "HTML",
                "Markdown",
                "TXT",
                "EPUB",
                "RTF",
                "ODT"
            ],
            state="readonly",
            width=22,
            font=("Segoe UI", 11)
        )
        self.convert_type.set("PDF")
        self.convert_type.pack(side=tk.LEFT, padx=(10, 0))
        
        # 3. 转换按钮
        action_frame = tk.Frame(content_frame, bg="#ffffff")
        action_frame.pack(fill=tk.X, pady=(0, 25))
        
        self.convert_btn = tk.Button(
            action_frame,
            text="🚀 开始转换",
            command=self.convert,
            bg="#10b981",
            fg="white",
            activebackground="#059669",
            activeforeground="white",
            font=("Segoe UI", 13, "bold"),
            relief=tk.FLAT,
            padx=40,
            pady=12,
            cursor="hand2"
        )
        self.convert_btn.pack()
        
        # 4. 状态
        status_frame = tk.Frame(content_frame, bg="#ffffff")
        status_frame.pack(fill=tk.X, pady=(0, 25))
        
        self.status_label = tk.Label(
            status_frame,
            text="准备就绪",
            font=("Segoe UI", 11),
            bg="#ffffff",
            fg="#64748b"
        )
        self.status_label.pack()
        
        # 5. 支持格式说明
        info_frame = tk.Frame(content_frame, bg="#eff6ff", padx=20, pady=15, relief=tk.FLAT)
        info_frame.pack(fill=tk.X)
        
        tk.Label(
            info_frame,
            text="📋 支持格式",
            font=("Segoe UI", 10, "bold"),
            bg="#eff6ff",
            fg="#1e40af"
        ).pack(anchor="w")
        
        formats_text = (
            "输入: DOCX, HTML, MD, TXT, RTF, ODT, EPUB...\n"
            "输出: PDF, DOCX, HTML, Markdown, TXT, EPUB, RTF, ODT..."
        )
        tk.Label(
            info_frame,
            text=formats_text,
            font=("Segoe UI", 9),
            bg="#eff6ff",
            fg="#3b82f6",
            justify=tk.LEFT
        ).pack(anchor="w", pady=(5, 0))
        
        self.input_file = None
    
    def select_file(self):
        self.input_file = filedialog.askopenfilename(
            title="选择文件",
            filetypes=[
                ("所有支持的文件", "*.docx *.html *.md *.txt *.rtf *.odt *.epub"),
                ("Word 文档", "*.docx"),
                ("网页文件", "*.html *.htm"),
                ("Markdown", "*.md"),
                ("文本文件", "*.txt"),
                ("所有文件", "*.*")
            ]
        )
        if self.input_file:
            filename = os.path.basename(self.input_file)
            self.file_label.config(text=f"✓ {filename}", fg="#059669", bg="#f0fdf4")
    
    def convert(self):
        if not self.input_file:
            messagebox.showwarning("提示", "请先选择文件！")
            return
        
        # 检查输入文件是否是 PDF
        input_ext = os.path.splitext(self.input_file)[1].lower()
        if input_ext == ".pdf":
            messagebox.showwarning("提示", "PDF 文件不支持作为输入格式，请选择其他格式！")
            return
        
        output_type = self.convert_type.get()
        try:
            self.status_label.config(text="正在转换...", fg="#2563eb")
            self.convert_btn.config(state=tk.DISABLED, bg="#9ca3af")
            self.root.update()
            
            # 解析输出类型
            ext_map = {
                "PDF": "pdf",
                "DOCX (Word)": "docx",
                "HTML": "html",
                "Markdown": "md",
                "TXT": "txt",
                "EPUB": "epub",
                "RTF": "rtf",
                "ODT": "odt"
            }
            output_ext = ext_map[output_type]
            output_dir = os.path.dirname(self.input_file)
            filename = os.path.splitext(os.path.basename(self.input_file))[0]
            output_path = os.path.join(output_dir, f"{filename}.{output_ext}")
            
            # 输入格式映射
            input_ext_map = {
                ".docx": "docx",
                ".html": "html",
                ".htm": "html",
                ".md": "markdown",
                ".txt": "markdown",
                ".rtf": "rtf",
                ".odt": "odt",
                ".epub": "epub"
            }
            input_format = input_ext_map.get(input_ext, None)
            
            # 使用 pandoc 转换
            if input_format:
                pypandoc.convert_file(
                    self.input_file,
                    output_ext,
                    outputfile=output_path,
                    format=input_format
                )
            else:
                pypandoc.convert_file(
                    self.input_file,
                    output_ext,
                    outputfile=output_path
                )
            
            messagebox.showinfo("成功", f"转换完成！\n\n文件已保存至:\n{output_path}")
            self.status_label.config(text="✓ 转换成功", fg="#10b981")
            
        except Exception as e:
            messagebox.showerror("错误", f"转换失败:\n\n{str(e)}")
            self.status_label.config(text="✗ 转换失败", fg="#ef4444")
        finally:
            self.convert_btn.config(state=tk.NORMAL, bg="#10b981")


if __name__ == "__main__":
    root = tk.Tk()
    app = PandocConverter(root)
    root.mainloop()

