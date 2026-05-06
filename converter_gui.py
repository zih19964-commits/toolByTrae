
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from PIL import Image
import os


class UniversalConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("万能格式转换工具 v2.0")
        self.root.geometry("650x500")
        
        # 主标题
        tk.Label(root, text="万能格式转换工具", font=("Arial", 16, "bold")).pack(pady=15)
        
        # 选择文件按钮
        self.select_btn = tk.Button(root, text="📁 选择文件", command=self.select_file, font=("Arial", 12), bg="#2196F3", fg="white", padx=20)
        self.select_btn.pack(pady=15)
        
        # 文件路径显示
        self.file_label = tk.Label(root, text="未选择文件", fg="gray", font=("Arial", 10))
        self.file_label.pack(pady=8)
        
        # 转换类型选择
        self.type_frame = tk.Frame(root)
        self.type_frame.pack(pady=15)
        
        tk.Label(self.type_frame, text="转换为: ", font=("Arial", 12)).pack(side=tk.LEFT)
        
        self.convert_type = ttk.Combobox(self.type_frame, values=[
            "PDF", 
            "JPG", 
            "PNG"
        ], state="readonly", width=18, font=("Arial", 12))
        self.convert_type.set("PDF")
        self.convert_type.pack(side=tk.LEFT, padx=10)
        
        # 转换按钮
        self.convert_btn = tk.Button(root, text="🚀 开始转换", command=self.convert, bg="#4CAF50", fg="white", font=("Arial", 13, "bold"), width=18, height=2)
        self.convert_btn.pack(pady=20)
        
        # 支持格式说明
        info_text = "支持格式: JPG, PNG, BMP, GIF, TXT\n支持输出: PDF, JPG, PNG"
        tk.Label(root, text=info_text, fg="#666", font=("Arial", 9)).pack(pady=10)
        
        # 状态标签
        self.status_label = tk.Label(root, text="准备就绪", font=("Arial", 11))
        self.status_label.pack(pady=10)
        
        self.input_file = None
    
    def select_file(self):
        self.input_file = filedialog.askopenfilename(
            title="选择文件",
            filetypes=[
                ("所有支持的文件", "*.jpg *.jpeg *.png *.bmp *.gif *.txt"),
                ("图片文件", "*.jpg *.jpeg *.png *.bmp *.gif"),
                ("文本文件", "*.txt"),
                ("所有文件", "*.*")
            ]
        )
        if self.input_file:
            self.file_label.config(text=os.path.basename(self.input_file), fg="black")
    
    def convert(self):
        if not self.input_file:
            messagebox.showwarning("警告", "请先选择文件！")
            return
        
        output_type = self.convert_type.get()
        try:
            self.status_label.config(text="正在转换...", fg="blue")
            self.root.update()
            
            # 获取文件扩展名
            ext = os.path.splitext(self.input_file)[1].lower()
            output_dir = os.path.dirname(self.input_file)
            filename = os.path.splitext(os.path.basename(self.input_file))[0]
            
            # 图片转 PDF/其他图片格式
            if ext in ['.jpg', '.jpeg', '.png', '.bmp', '.gif']:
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
            
            messagebox.showinfo("成功", f"转换完成！\n文件已保存至: {output_path}")
            self.status_label.config(text="转换完成", fg="green")
            
        except Exception as e:
            messagebox.showerror("错误", f"转换失败: {str(e)}")
            self.status_label.config(text="转换失败", fg="red")


if __name__ == "__main__":
    root = tk.Tk()
    app = UniversalConverter(root)
    root.mainloop()
