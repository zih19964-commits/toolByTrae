
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image
import pypandoc
import os


class IntegratedConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("万能格式转换工具 - 集成版")
        self.root.geometry("750x580")
        self.root.configure(bg="#f0f4f8")
        
        # 主容器
        main_frame = tk.Frame(root, bg="#f0f4f8", padx=25, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 标题
        title_label = tk.Label(
            main_frame,
            text="📄 万能格式转换工具",
            font=("Segoe UI", 20, "bold"),
            bg="#f0f4f8",
            fg="#1a365d"
        )
        title_label.pack(pady=(0, 15))
        
        # 模式选择
        mode_frame = tk.Frame(main_frame, bg="#ffffff", padx=20, pady=15)
        mode_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            mode_frame,
            text="选择转换模式:",
            font=("Segoe UI", 11, "bold"),
            bg="#ffffff",
            fg="#1e293b"
        ).pack(anchor="w", pady=(0, 10))
        
        self.mode_var = tk.StringVar(value="image")
        
        image_radio = tk.Radiobutton(
            mode_frame,
            text="🖼️  图片格式转换（JPG/PNG ↔ PDF）",
            variable=self.mode_var,
            value="image",
            command=self.switch_mode,
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#374151",
            selectcolor="#dbeafe",
            indicatoron=0,
            width=40,
            relief=tk.RIDGE,
            padx=10,
            pady=5
        )
        image_radio.pack(side=tk.LEFT, padx=(0, 10))
        
        doc_radio = tk.Radiobutton(
            mode_frame,
            text="📝  文档格式转换（Word ↔ PDF ↔ Markdown...）",
            variable=self.mode_var,
            value="document",
            command=self.switch_mode,
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#374151",
            selectcolor="#dbeafe",
            indicatoron=0,
            width=40,
            relief=tk.RIDGE,
            padx=10,
            pady=5
        )
        doc_radio.pack(side=tk.LEFT)
        
        # 内容区域
        self.content_frame = tk.Frame(main_frame, bg="#ffffff", padx=30, pady=25)
        self.content_frame.pack(fill=tk.BOTH, expand=True)
        
        # 状态
        status_frame = tk.Frame(main_frame, bg="#f0f4f8")
        status_frame.pack(fill=tk.X, pady=(10, 0))
        
        self.status_label = tk.Label(
            status_frame,
            text="准备就绪",
            font=("Segoe UI", 10),
            bg="#f0f4f8",
            fg="#64748b"
        )
        self.status_label.pack()
        
        self.input_file = None
        self.switch_mode()
    
    def switch_mode(self):
        # 清空内容区域
        for widget in self.content_frame.winfo_children():
            widget.destroy()
        
        if self.mode_var.get() == "image":
            self.setup_image_mode()
        else:
            self.setup_document_mode()
    
    def setup_image_mode(self):
        # 图片转换界面
        tk.Label(
            self.content_frame,
            text="图片格式转换",
            font=("Segoe UI", 13, "bold"),
            bg="#ffffff",
            fg="#1e293b"
        ).pack(anchor="w", pady=(0, 15))
        
        # 文件选择
        file_frame = tk.Frame(self.content_frame, bg="#ffffff")
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            file_frame,
            text="选择图片:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(anchor="w")
        
        self.img_select_btn = tk.Button(
            file_frame,
            text="📁  浏览图片",
            command=self.select_image_file,
            font=("Segoe UI", 10),
            bg="#2563eb",
            fg="white",
            activebackground="#1d4ed8",
            activeforeground="white",
            relief=tk.FLAT,
            padx=20,
            pady=6,
            cursor="hand2"
        )
        self.img_select_btn.pack(anchor="w", pady=(8, 8))
        
        self.img_file_label = tk.Label(
            self.content_frame,
            text="未选择文件",
            font=("Segoe UI", 9),
            bg="#f1f5f9",
            fg="#64748b",
            wraplength=650,
            padx=12,
            pady=8,
            anchor="w"
        )
        self.img_file_label.pack(fill=tk.X, pady=(0, 15))
        
        # 格式选择
        type_frame = tk.Frame(self.content_frame, bg="#ffffff")
        type_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            type_frame,
            text="转换为:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(side=tk.LEFT)
        
        self.img_convert_type = ttk.Combobox(
            type_frame,
            values=["PDF", "JPG", "PNG"],
            state="readonly",
            width=18,
            font=("Segoe UI", 10)
        )
        self.img_convert_type.set("PDF")
        self.img_convert_type.pack(side=tk.LEFT, padx=(10, 0))
        
        # 转换按钮
        self.img_convert_btn = tk.Button(
            self.content_frame,
            text="🚀 开始转换",
            command=self.convert_image,
            bg="#10b981",
            fg="white",
            activebackground="#059669",
            activeforeground="white",
            font=("Segoe UI", 12, "bold"),
            relief=tk.FLAT,
            padx=35,
            pady=10,
            cursor="hand2"
        )
        self.img_convert_btn.pack(pady=(15, 10))
        
        # 支持格式
        info_frame = tk.Frame(self.content_frame, bg="#eff6ff", padx=15, pady=12)
        info_frame.pack(fill=tk.X, pady=(10, 0))
        
        tk.Label(
            info_frame,
            text="支持格式: JPG, PNG, BMP, GIF  →  PDF, JPG, PNG",
            font=("Segoe UI", 9),
            bg="#eff6ff",
            fg="#3b82f6"
        ).pack(anchor="w")
    
    def setup_document_mode(self):
        # 文档转换界面
        tk.Label(
            self.content_frame,
            text="文档格式转换",
            font=("Segoe UI", 13, "bold"),
            bg="#ffffff",
            fg="#1e293b"
        ).pack(anchor="w", pady=(0, 15))
        
        # 文件选择
        file_frame = tk.Frame(self.content_frame, bg="#ffffff")
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            file_frame,
            text="选择文档:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(anchor="w")
        
        self.doc_select_btn = tk.Button(
            file_frame,
            text="📁  浏览文档",
            command=self.select_doc_file,
            font=("Segoe UI", 10),
            bg="#2563eb",
            fg="white",
            activebackground="#1d4ed8",
            activeforeground="white",
            relief=tk.FLAT,
            padx=20,
            pady=6,
            cursor="hand2"
        )
        self.doc_select_btn.pack(anchor="w", pady=(8, 8))
        
        self.doc_file_label = tk.Label(
            self.content_frame,
            text="未选择文件",
            font=("Segoe UI", 9),
            bg="#f1f5f9",
            fg="#64748b",
            wraplength=650,
            padx=12,
            pady=8,
            anchor="w"
        )
        self.doc_file_label.pack(fill=tk.X, pady=(0, 15))
        
        # 格式选择
        type_frame = tk.Frame(self.content_frame, bg="#ffffff")
        type_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            type_frame,
            text="转换为:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(side=tk.LEFT)
        
        self.doc_convert_type = ttk.Combobox(
            type_frame,
            values=["PDF", "DOCX (Word)", "HTML", "Markdown", "TXT", "EPUB", "RTF", "ODT"],
            state="readonly",
            width=18,
            font=("Segoe UI", 10)
        )
        self.doc_convert_type.set("PDF")
        self.doc_convert_type.pack(side=tk.LEFT, padx=(10, 0))
        
        # 转换按钮
        self.doc_convert_btn = tk.Button(
            self.content_frame,
            text="🚀 开始转换",
            command=self.convert_document,
            bg="#10b981",
            fg="white",
            activebackground="#059669",
            activeforeground="white",
            font=("Segoe UI", 12, "bold"),
            relief=tk.FLAT,
            padx=35,
            pady=10,
            cursor="hand2"
        )
        self.doc_convert_btn.pack(pady=(15, 10))
        
        # 支持格式
        info_frame = tk.Frame(self.content_frame, bg="#eff6ff", padx=15, pady=12)
        info_frame.pack(fill=tk.X, pady=(10, 0))
        
        tk.Label(
            info_frame,
            text="支持格式: DOCX, HTML, MD, TXT, RTF, ODT, EPUB  ↔  PDF, DOCX, HTML, Markdown, TXT, EPUB, RTF, ODT",
            font=("Segoe UI", 9),
            bg="#eff6ff",
            fg="#3b82f6",
            wraplength=650,
            justify=tk.LEFT
        ).pack(anchor="w")
    
    def select_image_file(self):
        self.input_file = filedialog.askopenfilename(
            title="选择图片",
            filetypes=[
                ("图片文件", "*.jpg *.jpeg *.png *.bmp *.gif"),
                ("所有文件", "*.*")
            ]
        )
        if self.input_file:
            filename = os.path.basename(self.input_file)
            self.img_file_label.config(text=f"✓ {filename}", fg="#059669", bg="#f0fdf4")
    
    def select_doc_file(self):
        self.input_file = filedialog.askopenfilename(
            title="选择文档",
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
            self.doc_file_label.config(text=f"✓ {filename}", fg="#059669", bg="#f0fdf4")
    
    def convert_image(self):
        if not self.input_file:
            messagebox.showwarning("提示", "请先选择图片！")
            return
        
        output_type = self.img_convert_type.get()
        try:
            self.status_label.config(text="正在转换...", fg="#2563eb")
            self.img_convert_btn.config(state=tk.DISABLED, bg="#9ca3af")
            self.root.update()
            
            ext = os.path.splitext(self.input_file)[1].lower()
            output_dir = os.path.dirname(self.input_file)
            filename = os.path.splitext(os.path.basename(self.input_file))[0]
            
            img = Image.open(self.input_file)
            
            # 处理透明度
            if img.mode == 'RGBA':
                background = Image.new('RGB', img.size, (255, 255, 255))
                background.paste(img, mask=img.split()[3])
                img = background
            elif img.mode != 'RGB' and output_type == 'PDF':
                img = img.convert('RGB')
            
            if output_type == 'PDF':
                output_path = os.path.join(output_dir, f"{filename}.pdf")
                img.save(output_path, 'PDF', resolution=100.0)
            elif output_type == 'JPG':
                output_path = os.path.join(output_dir, f"{filename}.jpg")
                if img.mode == 'RGBA':
                    background = Image.new('RGB', img.size, (255, 255, 255))
                    background.paste(img, mask=img.split()[3])
                    img = background
                img.save(output_path, 'JPEG', quality=95)
            elif output_type == 'PNG':
                output_path = os.path.join(output_dir, f"{filename}.png")
                img.save(output_path, 'PNG')
            
            messagebox.showinfo("成功", f"转换完成！\n\n文件已保存至:\n{output_path}")
            self.status_label.config(text="✓ 转换成功", fg="#10b981")
            
        except Exception as e:
            messagebox.showerror("错误", f"转换失败:\n\n{str(e)}")
            self.status_label.config(text="✗ 转换失败", fg="#ef4444")
        finally:
            self.img_convert_btn.config(state=tk.NORMAL, bg="#10b981")
    
    def convert_document(self):
        if not self.input_file:
            messagebox.showwarning("提示", "请先选择文档！")
            return
        
        input_ext = os.path.splitext(self.input_file)[1].lower()
        if input_ext == ".pdf":
            messagebox.showwarning("提示", "PDF 文件不支持作为输入格式，请选择其他格式！")
            return
        
        output_type = self.doc_convert_type.get()
        try:
            self.status_label.config(text="正在转换...", fg="#2563eb")
            self.doc_convert_btn.config(state=tk.DISABLED, bg="#9ca3af")
            self.root.update()
            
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
            self.doc_convert_btn.config(state=tk.NORMAL, bg="#10b981")


if __name__ == "__main__":
    root = tk.Tk()
    app = IntegratedConverter(root)
    root.mainloop()
