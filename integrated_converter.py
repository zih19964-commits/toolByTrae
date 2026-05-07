
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image
import pypandoc
import os
import json
import subprocess
import threading
import shutil
import glob as glob_module
import tempfile
from datetime import datetime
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


class SettingsDialog:
    def __init__(self, parent, config, save_callback):
        self.config = config
        self.save_callback = save_callback
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title("设置")
        self.dialog.geometry("500x450")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        self.dialog.configure(bg="#f0f4f8")
        
        main_frame = tk.Frame(self.dialog, bg="#f0f4f8", padx=30, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        tk.Label(
            main_frame,
            text="设置",
            font=("Segoe UI", 16, "bold"),
            bg="#f0f4f8",
            fg="#1a365d"
        ).pack(pady=(0, 20))
        
        save_mode_frame = tk.Frame(main_frame, bg="#ffffff", padx=20, pady=15)
        save_mode_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            save_mode_frame,
            text="保存模式:",
            font=("Segoe UI", 11, "bold"),
            bg="#ffffff",
            fg="#1e293b"
        ).pack(anchor="w", pady=(0, 10))
        
        self.save_mode_var = tk.StringVar(value=config.get("save_mode", "default"))
        
        default_radio = tk.Radiobutton(
            save_mode_frame,
            text="默认保存：直接输出到指定文件夹",
            variable=self.save_mode_var,
            value="default",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#374151",
            selectcolor="#dbeafe",
            indicatoron=0,
            width=45,
            relief=tk.RIDGE,
            padx=10,
            pady=5
        )
        default_radio.pack(anchor="w", pady=(0, 5))
        
        tk.Label(
            save_mode_frame,
            text="  转换完成后直接保存到输出文件夹，同名文件会被覆盖",
            font=("Segoe UI", 8),
            bg="#ffffff",
            fg="#64748b"
        ).pack(anchor="w", pady=(0, 10))
        
        custom_radio = tk.Radiobutton(
            save_mode_frame,
            text="自定义保存：转换后选择保存位置和文件名",
            variable=self.save_mode_var,
            value="custom",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#374151",
            selectcolor="#dbeafe",
            indicatoron=0,
            width=45,
            relief=tk.RIDGE,
            padx=10,
            pady=5
        )
        custom_radio.pack(anchor="w", pady=(0, 5))
        
        tk.Label(
            save_mode_frame,
            text="  转换完成后在缓存区，您可以自定义保存位置和文件名后再保存",
            font=("Segoe UI", 8),
            bg="#ffffff",
            fg="#64748b"
        ).pack(anchor="w")
        
        libreoffice_frame = tk.Frame(main_frame, bg="#ffffff", padx=20, pady=15)
        libreoffice_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            libreoffice_frame,
            text="LibreOffice 路径（可选）:",
            font=("Segoe UI", 11, "bold"),
            bg="#ffffff",
            fg="#1e293b"
        ).pack(anchor="w", pady=(0, 10))
        
        path_frame = tk.Frame(libreoffice_frame, bg="#ffffff")
        path_frame.pack(fill=tk.X)
        
        self.libreoffice_path_var = tk.StringVar(value=config.get("libreoffice_path", ""))
        
        tk.Entry(
            path_frame,
            textvariable=self.libreoffice_path_var,
            font=("Segoe UI", 9),
            width=50
        ).pack(side=tk.LEFT, padx=(0, 5))
        
        tk.Button(
            path_frame,
            text="浏览",
            command=self.browse_libreoffice,
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            relief=tk.FLAT,
            padx=10,
            pady=3,
            cursor="hand2"
        ).pack(side=tk.LEFT)
        
        btn_frame = tk.Frame(main_frame, bg="#f0f4f8")
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        
        tk.Button(
            btn_frame,
            text="保存设置",
            command=self.save_settings,
            font=("Segoe UI", 11, "bold"),
            bg="#2563eb",
            fg="white",
            activebackground="#1d4ed8",
            relief=tk.FLAT,
            padx=25,
            pady=8,
            cursor="hand2"
        ).pack(side=tk.RIGHT, padx=(10, 0))
        
        tk.Button(
            btn_frame,
            text="取消",
            command=self.dialog.destroy,
            font=("Segoe UI", 11),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            relief=tk.FLAT,
            padx=25,
            pady=8,
            cursor="hand2"
        ).pack(side=tk.RIGHT)
    
    def browse_libreoffice(self):
        path = filedialog.askopenfilename(
            title="选择 LibreOffice 可执行文件",
            filetypes=[("可执行文件", "*.exe"), ("所有文件", "*.*")]
        )
        if path:
            self.libreoffice_path_var.set(path)
    
    def save_settings(self):
        self.config["save_mode"] = self.save_mode_var.get()
        self.config["libreoffice_path"] = self.libreoffice_path_var.get()
        self.save_callback(self.config)
        self.dialog.destroy()


class OutputFileDialog:
    def __init__(self, parent, converted_files, save_callback):
        self.converted_files = converted_files
        self.save_callback = save_callback
        self.selected_files = []
        
        self.dialog = tk.Toplevel(parent)
        self.dialog.title("转换完成 - 选择保存文件")
        self.dialog.geometry("700x500")
        self.dialog.transient(parent)
        self.dialog.grab_set()
        
        self.dialog.configure(bg="#f0f4f8")
        
        main_frame = tk.Frame(self.dialog, bg="#f0f4f8", padx=20, pady=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        tk.Label(
            main_frame,
            text=f"转换完成！共 {len(converted_files)} 个文件，请选择要保存的文件:",
            font=("Segoe UI", 11, "bold"),
            bg="#f0f4f8",
            fg="#1a365d"
        ).pack(pady=(0, 10))
        
        list_frame = tk.Frame(main_frame, bg="#ffffff", padx=10, pady=10)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        columns = ("select", "original", "output", "size")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=12)
        
        self.tree.heading("select", text="选择")
        self.tree.heading("original", text="原始文件")
        self.tree.heading("output", text="输出文件名")
        self.tree.heading("size", text="大小")
        
        self.tree.column("select", width=50, anchor="center")
        self.tree.column("original", width=200)
        self.tree.column("output", width=250)
        self.tree.column("size", width=80, anchor="center")
        
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        for i, file_info in enumerate(converted_files):
            checkbox = "✓"
            self.tree.insert("", "end", values=(
                checkbox,
                file_info["original_name"],
                file_info["output_name"],
                file_info["size"]
            ), tags=(i,))
        
        self.tree.tag_configure("selected", background="#dbeafe")
        
        self.tree.bind("<Double-1>", self.toggle_selection)
        
        btn_frame = tk.Frame(main_frame, bg="#f0f4f8")
        btn_frame.pack(fill=tk.X)
        
        tk.Button(
            btn_frame,
            text="全选",
            command=self.select_all,
            font=("Segoe UI", 10),
            bg="#64748b",
            fg="white",
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor="hand2"
        ).pack(side=tk.LEFT, padx=(0, 5))
        
        tk.Button(
            btn_frame,
            text="取消全选",
            command=self.deselect_all,
            font=("Segoe UI", 10),
            bg="#64748b",
            fg="white",
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor="hand2"
        ).pack(side=tk.LEFT, padx=(0, 5))
        
        tk.Button(
            btn_frame,
            text="保存选中文件",
            command=self.save_selected,
            font=("Segoe UI", 11, "bold"),
            bg="#10b981",
            fg="white",
            activebackground="#059669",
            relief=tk.FLAT,
            padx=25,
            pady=5,
            cursor="hand2"
        ).pack(side=tk.RIGHT, padx=(10, 0))
        
        tk.Button(
            btn_frame,
            text="取消",
            command=self.cancel,
            font=("Segoe UI", 10),
            bg="#64748b",
            fg="white",
            relief=tk.FLAT,
            padx=25,
            pady=5,
            cursor="hand2"
        ).pack(side=tk.RIGHT)
    
    def toggle_selection(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            values = list(self.tree.item(item, "values"))
            if values[0] == "✓":
                values[0] = ""
                self.tree.item(item, values=values)
                self.tree.item(item, tags=())
            else:
                values[0] = "✓"
                self.tree.item(item, values=values)
                self.tree.item(item, tags=("selected",))
    
    def select_all(self):
        for item in self.tree.get_children():
            values = list(self.tree.item(item, "values"))
            values[0] = "✓"
            self.tree.item(item, values=values)
            self.tree.item(item, tags=("selected",))
    
    def deselect_all(self):
        for item in self.tree.get_children():
            values = list(self.tree.item(item, "values"))
            values[0] = ""
            self.tree.item(item, values=values)
            self.tree.item(item, tags=())
    
    def save_selected(self):
        self.selected_files = []
        for item in self.tree.get_children():
            values = self.tree.item(item, "values")
            if values[0] == "✓":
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
        self.root.title("万能格式转换工具 - 集成版")
        self.root.geometry("1200x1020")
        self.root.configure(bg="#f0f4f8")
        
        self.config = self.load_config()
        self.input_files = []
        self.output_folder = self.config.get("last_output_folder", None)
        self.converted_files = []
        self.temp_dir = None
        
        main_frame = tk.Frame(root, bg="#f0f4f8", padx=40, pady=30)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        top_frame = tk.Frame(main_frame, bg="#f0f4f8")
        top_frame.pack(fill=tk.X, pady=(0, 10))
        
        title_label = tk.Label(
            top_frame,
            text="万能格式转换工具",
            font=("Segoe UI", 20, "bold"),
            bg="#f0f4f8",
            fg="#1a365d"
        )
        title_label.pack(side=tk.LEFT, pady=(0, 15))
        
        settings_btn = tk.Button(
            top_frame,
            text="设置",
            command=self.open_settings,
            font=("Segoe UI", 11),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            relief=tk.FLAT,
            padx=20,
            pady=5,
            cursor="hand2"
        )
        settings_btn.pack(side=tk.RIGHT, pady=(0, 15))
        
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
            text="图片格式转换（JPG/PNG ↔ PDF）",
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
            text="文档格式转换（Word ↔ PDF ↔ Markdown...）",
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
        doc_radio.pack(side=tk.LEFT, padx=(0, 10))
        
        pdf_radio = tk.Radiobutton(
            mode_frame,
            text="PDF 格式转换（PDF → Word/Markdown...）",
            variable=self.mode_var,
            value="pdf",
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
        pdf_radio.pack(side=tk.LEFT)
        
        self.content_frame = tk.Frame(main_frame, bg="#ffffff", padx=35, pady=30)
        self.content_frame.pack(fill=tk.BOTH, expand=True)
        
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
        
        self.switch_mode()
    
    def load_config(self):
        default_config = {
            "version": CONFIG_VERSION,
            "last_input_folder": "",
            "last_output_folder": "",
            "libreoffice_path": "",
            "save_mode": "default"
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
            except (json.JSONDecodeError, IOError, KeyError) as e:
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
            if p1 < p2:
                return -1
            if p1 > p2:
                return 1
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
            result = subprocess.run(
                ["where", "soffice"],
                capture_output=True,
                text=True,
                timeout=5
            )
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
    
    def setup_image_mode(self):
        tk.Label(
            self.content_frame,
            text="图片格式转换",
            font=("Segoe UI", 13, "bold"),
            bg="#ffffff",
            fg="#1e293b"
        ).pack(anchor="w", pady=(0, 15))
        
        file_frame = tk.Frame(self.content_frame, bg="#ffffff")
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            file_frame,
            text="选择图片（支持多选）:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(anchor="w")
        
        btn_group = tk.Frame(file_frame, bg="#ffffff")
        btn_group.pack(anchor="w")
        
        self.img_select_btn = tk.Button(
            btn_group,
            text="浏览图片",
            command=self.select_image_files,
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
        self.img_select_btn.pack(side=tk.LEFT, padx=(0, 8))
        
        self.img_open_input_btn = tk.Button(
            btn_group,
            text="打开文件夹",
            command=lambda: self.open_folder(self._get_last_input_dir()),
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            activeforeground="white",
            relief=tk.FLAT,
            padx=15,
            pady=6,
            cursor="hand2"
        )
        self.img_open_input_btn.pack(side=tk.LEFT, padx=(10, 8))
        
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
        
        output_frame = tk.Frame(self.content_frame, bg="#ffffff")
        output_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            output_frame,
            text="输出文件夹:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(anchor="w")
        
        output_btn_group = tk.Frame(output_frame, bg="#ffffff")
        output_btn_group.pack(anchor="w")
        
        self.img_output_btn = tk.Button(
            output_btn_group,
            text="选择输出位置（可选，默认同目录）",
            command=self.select_output_folder_img,
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            activeforeground="white",
            relief=tk.FLAT,
            padx=18,
            pady=5,
            cursor="hand2"
        )
        self.img_output_btn.pack(side=tk.LEFT, padx=(0, 8))
        
        self.img_open_output_btn = tk.Button(
            output_btn_group,
            text="打开输出文件夹",
            command=lambda: self.open_folder(self._get_output_dir()),
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            activeforeground="white",
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor="hand2"
        )
        self.img_open_output_btn.pack(side=tk.LEFT, padx=(10, 8))
        
        save_mode_text = "保存模式: 默认保存" if self.config.get("save_mode") == "default" else "保存模式: 自定义保存"
        
        self.img_save_mode_label = tk.Label(
            self.content_frame,
            text=save_mode_text,
            font=("Segoe UI", 8),
            bg="#dbeafe",
            fg="#1e40af",
            padx=12,
            pady=7,
            anchor="w"
        )
        self.img_save_mode_label.pack(fill=tk.X, pady=(0, 15))
        
        output_text = "默认：与输入文件同目录"
        output_color = "#6b7280"
        output_bg = "#f1f5f9"
        if self.output_folder:
            output_text = f"输出位置: {self.output_folder}"
            output_color = "#059669"
            output_bg = "#f0fdf4"
        
        self.img_output_label = tk.Label(
            self.content_frame,
            text=output_text,
            font=("Segoe UI", 8),
            bg=output_bg,
            fg=output_color,
            wraplength=650,
            padx=12,
            pady=7,
            anchor="w"
        )
        self.img_output_label.pack(fill=tk.X, pady=(0, 15))
        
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
        
        self.img_progress = ttk.Progressbar(
            self.content_frame,
            mode='determinate',
            length=600
        )
        self.img_progress.pack(fill=tk.X, pady=(0, 10))
        self.img_progress.pack_forget()
        
        self.img_convert_btn = tk.Button(
            self.content_frame,
            text="开始转换",
            command=self.convert_image,
            bg="#10b981",
            fg="white",
            activebackground="#059669",
            activeforeground="white",
            font=("Segoe UI", 12, "bold"),
            relief=tk.FLAT,
            padx=35,
            pady=3,
            cursor="hand2"
        )
        self.img_convert_btn.pack(pady=(15, 10))
        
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
        tk.Label(
            self.content_frame,
            text="文档格式转换",
            font=("Segoe UI", 13, "bold"),
            bg="#ffffff",
            fg="#1e293b"
        ).pack(anchor="w", pady=(0, 15))
        
        file_frame = tk.Frame(self.content_frame, bg="#ffffff")
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            file_frame,
            text="选择文档（支持多选）:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(anchor="w")
        
        btn_group = tk.Frame(file_frame, bg="#ffffff")
        btn_group.pack(anchor="w")
        
        self.doc_select_btn = tk.Button(
            btn_group,
            text="浏览文档",
            command=self.select_doc_files,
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
        self.doc_select_btn.pack(side=tk.LEFT, padx=(0, 8))
        
        self.doc_open_input_btn = tk.Button(
            btn_group,
            text="打开文件夹",
            command=lambda: self.open_folder(self._get_last_input_dir()),
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            activeforeground="white",
            relief=tk.FLAT,
            padx=15,
            pady=6,
            cursor="hand2"
        )
        self.doc_open_input_btn.pack(side=tk.LEFT, padx=(10, 8))
        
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
        
        output_frame = tk.Frame(self.content_frame, bg="#ffffff")
        output_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            output_frame,
            text="输出文件夹:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(anchor="w")
        
        output_btn_group = tk.Frame(output_frame, bg="#ffffff")
        output_btn_group.pack(anchor="w")
        
        self.doc_output_btn = tk.Button(
            output_btn_group,
            text="选择输出位置（可选，默认同目录）",
            command=self.select_output_folder_doc,
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            activeforeground="white",
            relief=tk.FLAT,
            padx=18,
            pady=5,
            cursor="hand2"
        )
        self.doc_output_btn.pack(side=tk.LEFT, padx=(0, 8))
        
        self.doc_open_output_btn = tk.Button(
            output_btn_group,
            text="打开输出文件夹",
            command=lambda: self.open_folder(self._get_output_dir()),
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            activeforeground="white",
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor="hand2"
        )
        self.doc_open_output_btn.pack(side=tk.LEFT, padx=(10, 8))
        
        save_mode_text = "保存模式: 默认保存" if self.config.get("save_mode") == "default" else "保存模式: 自定义保存"
        
        self.doc_save_mode_label = tk.Label(
            self.content_frame,
            text=save_mode_text,
            font=("Segoe UI", 8),
            bg="#dbeafe",
            fg="#1e40af",
            padx=12,
            pady=7,
            anchor="w"
        )
        self.doc_save_mode_label.pack(fill=tk.X, pady=(0, 15))
        
        output_text = "默认：与输入文件同目录"
        output_color = "#6b7280"
        output_bg = "#f1f5f9"
        if self.output_folder:
            output_text = f"输出位置: {self.output_folder}"
            output_color = "#059669"
            output_bg = "#f0fdf4"
        
        self.doc_output_label = tk.Label(
            self.content_frame,
            text=output_text,
            font=("Segoe UI", 8),
            bg=output_bg,
            fg=output_color,
            wraplength=650,
            padx=12,
            pady=7,
            anchor="w"
        )
        self.doc_output_label.pack(fill=tk.X, pady=(0, 15))
        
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
        
        self.doc_progress = ttk.Progressbar(
            self.content_frame,
            mode='determinate',
            length=600
        )
        self.doc_progress.pack(fill=tk.X, pady=(0, 10))
        self.doc_progress.pack_forget()
        
        self.doc_convert_btn = tk.Button(
            self.content_frame,
            text="开始转换",
            command=self.convert_document,
            bg="#10b981",
            fg="white",
            activebackground="#059669",
            activeforeground="white",
            font=("Segoe UI", 12, "bold"),
            relief=tk.FLAT,
            padx=35,
            pady=3,
            cursor="hand2"
        )
        self.doc_convert_btn.pack(pady=(15, 10))
        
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
    
    def setup_pdf_mode(self):
        tk.Label(
            self.content_frame,
            text="PDF 格式转换",
            font=("Segoe UI", 13, "bold"),
            bg="#ffffff",
            fg="#1e293b"
        ).pack(anchor="w", pady=(0, 15))
        
        libreoffice_available = self.find_libreoffice() is not None
        
        if not PDF2DOCX_AVAILABLE and not libreoffice_available and not PYMUPDF_AVAILABLE:
            tk.Label(
                self.content_frame,
                text="未找到可用的转换方式！",
                font=("Segoe UI", 11, "bold"),
                bg="#fef3c7",
                fg="#92400e",
                wraplength=650,
                padx=15,
                pady=10,
                anchor="w"
            ).pack(fill=tk.X, pady=(0, 10))
            tk.Label(
                self.content_frame,
                text="请安装 LibreOffice 或运行：python -m pip install pdf2docx PyMuPDF",
                font=("Segoe UI", 9),
                bg="#fffbeb",
                fg="#78350f",
                wraplength=650,
                padx=15,
                pady=10,
                anchor="w"
            ).pack(fill=tk.X, pady=(0, 15))
            return
        
        method_frame = tk.Frame(self.content_frame, bg="#ffffff")
        method_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            method_frame,
            text="转换方式：",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(side=tk.LEFT)
        
        method_options = []
        if libreoffice_available:
            method_options.append("LibreOffice")
        if PDF2DOCX_AVAILABLE:
            method_options.append("pdf2docx")
        if PYMUPDF_AVAILABLE:
            method_options.append("PyMuPDF")
        
        self.pdf_method = ttk.Combobox(
            method_frame,
            values=method_options,
            state="readonly",
            font=("Segoe UI", 9),
            width=15
        )
        if len(method_options) > 0:
            self.pdf_method.current(0)
        self.pdf_method.pack(side=tk.LEFT, padx=(10, 0))
        
        file_frame = tk.Frame(self.content_frame, bg="#ffffff")
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            file_frame,
            text="选择 PDF（支持多选）:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(anchor="w")
        
        btn_group = tk.Frame(file_frame, bg="#ffffff")
        btn_group.pack(anchor="w")
        
        self.pdf_select_btn = tk.Button(
            btn_group,
            text="浏览 PDF",
            command=self.select_pdf_files,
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
        self.pdf_select_btn.pack(side=tk.LEFT, padx=(0, 8))
        
        self.pdf_open_input_btn = tk.Button(
            btn_group,
            text="打开文件夹",
            command=lambda: self.open_folder(self._get_last_input_dir()),
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            activeforeground="white",
            relief=tk.FLAT,
            padx=15,
            pady=6,
            cursor="hand2"
        )
        self.pdf_open_input_btn.pack(side=tk.LEFT, padx=(10, 8))
        
        self.pdf_file_label = tk.Label(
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
        self.pdf_file_label.pack(fill=tk.X, pady=(0, 15))
        
        output_frame = tk.Frame(self.content_frame, bg="#ffffff")
        output_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            output_frame,
            text="输出文件夹:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(anchor="w")
        
        output_btn_group = tk.Frame(output_frame, bg="#ffffff")
        output_btn_group.pack(anchor="w")
        
        self.pdf_output_btn = tk.Button(
            output_btn_group,
            text="选择输出位置（可选，默认同目录）",
            command=self.select_output_folder_pdf,
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            activeforeground="white",
            relief=tk.FLAT,
            padx=18,
            pady=5,
            cursor="hand2"
        )
        self.pdf_output_btn.pack(side=tk.LEFT, padx=(0, 8))
        
        self.pdf_open_output_btn = tk.Button(
            output_btn_group,
            text="打开输出文件夹",
            command=lambda: self.open_folder(self._get_output_dir()),
            font=("Segoe UI", 9),
            bg="#64748b",
            fg="white",
            activebackground="#4b5563",
            activeforeground="white",
            relief=tk.FLAT,
            padx=15,
            pady=5,
            cursor="hand2"
        )
        self.pdf_open_output_btn.pack(side=tk.LEFT, padx=(10, 8))
        
        save_mode_text = "保存模式: 默认保存" if self.config.get("save_mode") == "default" else "保存模式: 自定义保存"
        
        self.pdf_save_mode_label = tk.Label(
            self.content_frame,
            text=save_mode_text,
            font=("Segoe UI", 8),
            bg="#dbeafe",
            fg="#1e40af",
            padx=12,
            pady=7,
            anchor="w"
        )
        self.pdf_save_mode_label.pack(fill=tk.X, pady=(0, 15))
        
        output_text = "默认：与输入文件同目录"
        output_color = "#6b7280"
        output_bg = "#f1f5f9"
        if self.output_folder:
            output_text = f"输出位置: {self.output_folder}"
            output_color = "#059669"
            output_bg = "#f0fdf4"
        
        self.pdf_output_label = tk.Label(
            self.content_frame,
            text=output_text,
            font=("Segoe UI", 8),
            bg=output_bg,
            fg=output_color,
            wraplength=650,
            padx=12,
            pady=7,
            anchor="w"
        )
        self.pdf_output_label.pack(fill=tk.X, pady=(0, 15))
        
        type_frame = tk.Frame(self.content_frame, bg="#ffffff")
        type_frame.pack(fill=tk.X, pady=(0, 15))
        
        tk.Label(
            type_frame,
            text="转换为:",
            font=("Segoe UI", 10),
            bg="#ffffff",
            fg="#475569"
        ).pack(side=tk.LEFT)
        
        self.pdf_convert_type = ttk.Combobox(
            type_frame,
            values=["DOCX (Word)", "TXT"],
            state="readonly",
            font=("Segoe UI", 9),
            width=20
        )
        self.pdf_convert_type.current(0)
        self.pdf_convert_type.pack(side=tk.LEFT, padx=(10, 0))
        
        self.pdf_progress = ttk.Progressbar(
            self.content_frame,
            mode='determinate',
            length=600
        )
        self.pdf_progress.pack(fill=tk.X, pady=(0, 10))
        self.pdf_progress.pack_forget()
        
        self.pdf_convert_btn = tk.Button(
            self.content_frame,
            text="开始转换",
            command=self.convert_pdf,
            font=("Segoe UI", 11, "bold"),
            bg="#10b981",
            fg="white",
            activebackground="#059669",
            activeforeground="white",
            relief=tk.FLAT,
            padx=30,
            pady=8,
            cursor="hand2"
        )
        self.pdf_convert_btn.pack(pady=(20, 0))
        
        info_frame = tk.Frame(self.content_frame, bg="#dbeafe", padx=15, pady=10)
        info_frame.pack(fill=tk.X, pady=(15, 0))
        
        tk.Label(
            info_frame,
            text="支持格式：PDF → DOCX (Word)、TXT\n可选择 LibreOffice、pdf2docx 或 PyMuPDF 进行转换",
            font=("Segoe UI", 9),
            bg="#dbeafe",
            fg="#1e40af",
            wraplength=650,
            anchor="w"
        ).pack()
    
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
        initial_dir = self._get_last_input_dir()
        
        files = filedialog.askopenfilenames(
            title="选择图片（可多选）",
            initialdir=initial_dir,
            filetypes=[
                ("图片文件", "*.jpg *.jpeg *.png *.bmp *.gif"),
                ("所有文件", "*.*")
            ]
        )
        
        if files:
            self.input_files = list(files)
            if len(self.input_files) == 1:
                filename = os.path.basename(self.input_files[0])
                self.img_file_label.config(text=f" {filename}", fg="#059669", bg="#f0fdf4")
            else:
                self.img_file_label.config(
                    text=f"已选择 {len(self.input_files)} 个文件",
                    fg="#059669",
                    bg="#f0fdf4"
                )
            self.config["last_input_folder"] = os.path.dirname(self.input_files[0])
            self.save_config()
    
    def select_doc_files(self):
        initial_dir = self._get_last_input_dir()
        
        files = filedialog.askopenfilenames(
            title="选择文档（可多选）",
            initialdir=initial_dir,
            filetypes=[
                ("所有支持的文件", "*.docx *.html *.md *.txt *.rtf *.odt *.epub"),
                ("Word 文档", "*.docx"),
                ("网页文件", "*.html *.htm"),
                ("Markdown", "*.md"),
                ("文本文件", "*.txt"),
                ("所有文件", "*.*")
            ]
        )
        
        if files:
            self.input_files = list(files)
            if len(self.input_files) == 1:
                filename = os.path.basename(self.input_files[0])
                self.doc_file_label.config(text=f" {filename}", fg="#059669", bg="#f0fdf4")
            else:
                self.doc_file_label.config(
                    text=f"已选择 {len(self.input_files)} 个文件",
                    fg="#059669",
                    bg="#f0fdf4"
                )
            self.config["last_input_folder"] = os.path.dirname(self.input_files[0])
            self.save_config()
    
    def select_pdf_files(self):
        initial_dir = self._get_last_input_dir()
        
        files = filedialog.askopenfilenames(
            title="选择 PDF（可多选）",
            initialdir=initial_dir,
            filetypes=[
                ("PDF 文件", "*.pdf"),
                ("所有文件", "*.*")
            ]
        )
        
        if files:
            self.input_files = list(files)
            if len(self.input_files) == 1:
                filename = os.path.basename(self.input_files[0])
                self.pdf_file_label.config(text=f" {filename}", fg="#059669", bg="#f0fdf4")
            else:
                self.pdf_file_label.config(
                    text=f"已选择 {len(self.input_files)} 个文件",
                    fg="#059669",
                    bg="#f0fdf4"
                )
            self.config["last_input_folder"] = os.path.dirname(self.input_files[0])
            self.save_config()
    
    def select_output_folder_img(self):
        initial_dir = self.output_folder if self.output_folder else os.path.expanduser("~")
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")
        
        folder = filedialog.askdirectory(title="选择输出文件夹", initialdir=initial_dir)
        if folder:
            self.output_folder = folder
            self.img_output_label.config(text=f"输出位置: {folder}", fg="#059669", bg="#f0fdf4")
            self.config["last_output_folder"] = folder
            self.save_config()
    
    def select_output_folder_doc(self):
        initial_dir = self.output_folder if self.output_folder else os.path.expanduser("~")
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")
        
        folder = filedialog.askdirectory(title="选择输出文件夹", initialdir=initial_dir)
        if folder:
            self.output_folder = folder
            self.doc_output_label.config(text=f"输出位置: {folder}", fg="#059669", bg="#f0fdf4")
            self.config["last_output_folder"] = folder
            self.save_config()
    
    def select_output_folder_pdf(self):
        initial_dir = self.output_folder if self.output_folder else os.path.expanduser("~")
        if not os.path.exists(initial_dir):
            initial_dir = os.path.expanduser("~")
        
        folder = filedialog.askdirectory(title="选择输出文件夹", initialdir=initial_dir)
        if folder:
            self.output_folder = folder
            self.pdf_output_label.config(text=f"输出位置: {folder}", fg="#059669", bg="#f0fdf4")
            self.config["last_output_folder"] = folder
            self.save_config()
    
    def convert_image(self):
        if not self.input_files:
            messagebox.showwarning("提示", "请先选择图片！")
            return
        
        self._cleanup_temp()
        
        self.img_progress.pack(fill=tk.X, pady=(0, 10))
        self.img_progress['value'] = 0
        
        thread = threading.Thread(target=self._convert_image_thread, daemon=True)
        thread.start()
    
    def _convert_image_thread(self):
        output_type = self.img_convert_type.get()
        total = len(self.input_files)
        success_count = 0
        error_count = 0
        errors = []
        converted_files = []
        
        save_mode = self.config.get("save_mode", "default")
        
        if save_mode == "custom":
            self.temp_dir = tempfile.mkdtemp(prefix="converter_")
            output_dir = self.temp_dir
        else:
            output_dir = self.output_folder if self.output_folder else os.path.dirname(self.input_files[0])
        
        for i, input_file in enumerate(self.input_files):
            try:
                ext = os.path.splitext(input_file)[1].lower()
                filename = os.path.splitext(os.path.basename(input_file))[0]
                
                img = Image.open(input_file)
                
                if img.mode == 'RGBA' and output_type in ['PDF', 'JPG']:
                    background = Image.new('RGB', img.size, (255, 255, 255))
                    background.paste(img, mask=img.split()[3])
                    img = background
                elif img.mode != 'RGB' and output_type == 'PDF':
                    img = img.convert('RGB')
                
                if output_type == 'PDF':
                    output_ext = "pdf"
                elif output_type == 'JPG':
                    output_ext = "jpg"
                else:
                    output_ext = "png"
                
                if save_mode == "default":
                    output_path = self._get_unique_filename(output_dir, filename, output_ext)
                else:
                    output_path = os.path.join(output_dir, f"{filename}.{output_ext}")
                
                if output_type == 'PDF':
                    img.save(output_path, 'PDF', resolution=100.0)
                elif output_type == 'JPG':
                    img.save(output_path, 'JPEG', quality=95)
                elif output_type == 'PNG':
                    img.save(output_path, 'PNG')
                
                file_size = os.path.getsize(output_path)
                size_str = self._format_size(file_size)
                
                converted_files.append({
                    "temp_path": output_path,
                    "original_name": os.path.basename(input_file),
                    "output_name": f"{filename}.{output_ext}",
                    "output_ext": output_ext,
                    "size": size_str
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
            
            progress = ((i + 1) / total) * 100
            self.root.after(0, self._update_progress, self.img_progress, progress)
        
        self.root.after(0, self._convert_image_complete, success_count, error_count, errors, converted_files)
    
    def _convert_image_complete(self, success_count, error_count, errors, converted_files):
        self.img_progress.pack_forget()
        self.img_convert_btn.config(state=tk.NORMAL, bg="#10b981")
        
        self.converted_files = converted_files
        
        if error_count > 0:
            error_msg = f"转换完成！\n\n成功: {success_count} 个\n失败: {error_count} 个\n\n错误详情:\n" + "\n".join(errors[:5])
            if len(errors) > 5:
                error_msg += f"\n... 还有 {len(errors) - 5} 个错误"
            messagebox.showwarning("部分失败", error_msg)
            self.status_label.config(text=f"部分失败 ({error_count} 个)", fg="#f59e0b")
        
        if success_count > 0:
            save_mode = self.config.get("save_mode", "default")
            
            if save_mode == "custom":
                self._show_output_file_dialog(converted_files, "image")
            else:
                messagebox.showinfo("成功", f"转换完成！\n\n成功: {success_count} 个文件\n\n文件已保存至:\n{self.output_folder if self.output_folder else os.path.dirname(self.input_files[0])}")
                self.status_label.config(text="转换成功", fg="#10b981")
    
    def convert_document(self):
        if not self.input_files:
            messagebox.showwarning("提示", "请先选择文档！")
            return
        
        for input_file in self.input_files:
            input_ext = os.path.splitext(input_file)[1].lower()
            if input_ext == ".pdf":
                messagebox.showwarning("提示", "PDF 文件不支持作为输入格式！")
                return
        
        self._cleanup_temp()
        
        self.doc_progress.pack(fill=tk.X, pady=(0, 10))
        self.doc_progress['value'] = 0
        
        thread = threading.Thread(target=self._convert_document_thread, daemon=True)
        thread.start()
    
    def _convert_document_thread(self):
        output_type = self.doc_convert_type.get()
        total = len(self.input_files)
        success_count = 0
        error_count = 0
        errors = []
        converted_files = []
        
        save_mode = self.config.get("save_mode", "default")
        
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
        
        if save_mode == "custom":
            self.temp_dir = tempfile.mkdtemp(prefix="converter_")
            output_dir = self.temp_dir
        else:
            output_dir = self.output_folder if self.output_folder else os.path.dirname(self.input_files[0])
        
        for i, input_file in enumerate(self.input_files):
            try:
                filename = os.path.splitext(os.path.basename(input_file))[0]
                
                if save_mode == "default":
                    output_path = self._get_unique_filename(output_dir, filename, output_ext)
                else:
                    output_path = os.path.join(output_dir, f"{filename}.{output_ext}")
                
                input_ext = os.path.splitext(input_file)[1].lower()
                input_format = input_ext_map.get(input_ext, None)
                
                if input_format:
                    pypandoc.convert_file(
                        input_file,
                        output_ext,
                        outputfile=output_path,
                        format=input_format
                    )
                else:
                    pypandoc.convert_file(
                        input_file,
                        output_ext,
                        outputfile=output_path
                    )
                
                file_size = os.path.getsize(output_path)
                size_str = self._format_size(file_size)
                
                converted_files.append({
                    "temp_path": output_path,
                    "original_name": os.path.basename(input_file),
                    "output_name": f"{filename}.{output_ext}",
                    "output_ext": output_ext,
                    "size": size_str
                })
                
                success_count += 1
                
            except FileNotFoundError:
                errors.append(f"{os.path.basename(input_file)}: 文件不存在")
                error_count += 1
            except PermissionError:
                errors.append(f"{os.path.basename(input_file)}: 权限不足")
                error_count += 1
            except RuntimeError as e:
                if "pandoc" in str(e).lower():
                    errors.append(f"{os.path.basename(input_file)}: Pandoc 未安装")
                else:
                    errors.append(f"{os.path.basename(input_file)}: 格式不支持")
                error_count += 1
            except Exception as e:
                errors.append(f"{os.path.basename(input_file)}: {str(e)}")
                error_count += 1
            
            progress = ((i + 1) / total) * 100
            self.root.after(0, self._update_progress, self.doc_progress, progress)
        
        self.root.after(0, self._convert_document_complete, success_count, error_count, errors, converted_files)
    
    def _convert_document_complete(self, success_count, error_count, errors, converted_files):
        self.doc_progress.pack_forget()
        self.doc_convert_btn.config(state=tk.NORMAL, bg="#10b981")
        
        self.converted_files = converted_files
        
        if error_count > 0:
            error_msg = f"转换完成！\n\n成功: {success_count} 个\n失败: {error_count} 个\n\n错误详情:\n" + "\n".join(errors[:5])
            if len(errors) > 5:
                error_msg += f"\n... 还有 {len(errors) - 5} 个错误"
            messagebox.showwarning("部分失败", error_msg)
            self.status_label.config(text=f"部分失败 ({error_count} 个)", fg="#f59e0b")
        
        if success_count > 0:
            save_mode = self.config.get("save_mode", "default")
            
            if save_mode == "custom":
                self._show_output_file_dialog(converted_files, "document")
            else:
                messagebox.showinfo("成功", f"转换完成！\n\n成功: {success_count} 个文件\n\n文件已保存至:\n{self.output_folder if self.output_folder else os.path.dirname(self.input_files[0])}")
                self.status_label.config(text="转换成功", fg="#10b981")
    
    def convert_pdf(self):
        if not self.input_files:
            messagebox.showwarning("提示", "请先选择 PDF 文件！")
            return
        
        self._cleanup_temp()
        
        self.pdf_progress.pack(fill=tk.X, pady=(0, 10))
        self.pdf_progress['value'] = 0
        
        thread = threading.Thread(target=self._convert_pdf_thread, daemon=True)
        thread.start()
    
    def _convert_pdf_thread(self):
        output_type = self.pdf_convert_type.get()
        method = self.pdf_method.get()
        total = len(self.input_files)
        success_count = 0
        error_count = 0
        errors = []
        converted_files = []
        
        save_mode = self.config.get("save_mode", "default")
        
        if save_mode == "custom":
            self.temp_dir = tempfile.mkdtemp(prefix="converter_")
            output_dir = self.temp_dir
        else:
            output_dir = self.output_folder if self.output_folder else os.path.dirname(self.input_files[0])
        
        for i, input_file in enumerate(self.input_files):
            try:
                filename = os.path.splitext(os.path.basename(input_file))[0]
                output_path = None
                
                if method == "LibreOffice":
                    libreoffice_path = self.find_libreoffice()
                    if not libreoffice_path:
                        raise FileNotFoundError("未找到 LibreOffice")
                    
                    ext_map = {"DOCX (Word)": "docx", "TXT": "txt"}
                    output_ext = ext_map.get(output_type, "docx")
                    
                    if save_mode == "default":
                        output_path = self._get_unique_filename(output_dir, filename, output_ext)
                    else:
                        output_path = os.path.join(output_dir, f"{filename}.{output_ext}")
                    
                    cmd_str = f'"{libreoffice_path}" --headless --convert-to {output_ext} --outdir "{output_dir}" "{input_file}"'
                    result = subprocess.run(cmd_str, capture_output=True, text=True, timeout=120, shell=True)
                    
                    if result.returncode != 0:
                        if PDF2DOCX_AVAILABLE and output_type == "DOCX (Word)":
                            cv = Converter(input_file)
                            cv.convert(output_path, start=0, end=None)
                            cv.close()
                        else:
                            error_msg = result.stderr if result.stderr else "未知错误"
                            raise Exception(f"LibreOffice 转换失败: {error_msg}")
                
                elif method == "pdf2docx":
                    if output_type == "DOCX (Word)":
                        output_ext = "docx"
                    else:
                        output_ext = "txt"
                    
                    if save_mode == "default":
                        output_path = self._get_unique_filename(output_dir, filename, output_ext)
                    else:
                        output_path = os.path.join(output_dir, f"{filename}.{output_ext}")
                    
                    if output_type == "DOCX (Word)":
                        cv = Converter(input_file)
                        cv.convert(output_path, start=0, end=None)
                        cv.close()
                    else:
                        if PYMUPDF_AVAILABLE:
                            doc = fitz.open(input_file)
                            text = ""
                            for page in doc:
                                text += page.get_text()
                            with open(output_path, "w", encoding="utf-8") as f:
                                f.write(text)
                        else:
                            raise ImportError("PyMuPDF 未安装")
                
                elif method == "PyMuPDF":
                    if output_type == "TXT":
                        output_ext = "txt"
                        if save_mode == "default":
                            output_path = self._get_unique_filename(output_dir, filename, output_ext)
                        else:
                            output_path = os.path.join(output_dir, f"{filename}.{output_ext}")
                        
                        doc = fitz.open(input_file)
                        text = ""
                        for page in doc:
                            text += page.get_text()
                        with open(output_path, "w", encoding="utf-8") as f:
                            f.write(text)
                    else:
                        raise ValueError("PyMuPDF 仅支持转换为 TXT")
                
                file_size = os.path.getsize(output_path)
                size_str = self._format_size(file_size)
                
                converted_files.append({
                    "temp_path": output_path,
                    "original_name": os.path.basename(input_file),
                    "output_name": f"{filename}.{output_ext}",
                    "output_ext": output_ext,
                    "size": size_str
                })
                
                success_count += 1
                
            except FileNotFoundError as e:
                if "LibreOffice" in str(e):
                    errors.append(f"{os.path.basename(input_file)}: LibreOffice 未找到")
                else:
                    errors.append(f"{os.path.basename(input_file)}: 文件不存在")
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
            
            progress = ((i + 1) / total) * 100
            self.root.after(0, self._update_progress, self.pdf_progress, progress)
        
        self.root.after(0, self._convert_pdf_complete, success_count, error_count, errors, converted_files)
    
    def _convert_pdf_complete(self, success_count, error_count, errors, converted_files):
        self.pdf_progress.pack_forget()
        self.pdf_convert_btn.config(state=tk.NORMAL, bg="#10b981")
        
        self.converted_files = converted_files
        
        if error_count > 0:
            error_msg = f"转换完成！\n\n成功: {success_count} 个\n失败: {error_count} 个\n\n错误详情:\n" + "\n".join(errors[:5])
            if len(errors) > 5:
                error_msg += f"\n... 还有 {len(errors) - 5} 个错误"
            messagebox.showwarning("部分失败", error_msg)
            self.status_label.config(text=f"部分失败 ({error_count} 个)", fg="#f59e0b")
        
        if success_count > 0:
            save_mode = self.config.get("save_mode", "default")
            
            if save_mode == "custom":
                self._show_output_file_dialog(converted_files, "pdf")
            else:
                messagebox.showinfo("成功", f"转换完成！\n\n成功: {success_count} 个文件\n\n文件已保存至:\n{self.output_folder if self.output_folder else os.path.dirname(self.input_files[0])}")
                self.status_label.config(text="转换成功", fg="#10b981")
    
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
                self.status_label.config(text=f"已保存 {saved_count} 个文件", fg="#10b981")
            else:
                messagebox.showwarning("提示", "没有文件被保存！")
                self.status_label.config(text="保存已取消", fg="#64748b")
        
        OutputFileDialog(self.root, converted_files, on_save_selected)
    
    def _format_size(self, size_bytes):
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        else:
            return f"{size_bytes / (1024 * 1024):.1f} MB"
    
    def _update_progress(self, progressbar, value):
        progressbar['value'] = value
        self.status_label.config(text=f"正在转换... {int(value)}%", fg="#2563eb")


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