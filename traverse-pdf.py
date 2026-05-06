from PIL import Image
import os

# ========== 配置区域 ==========

# 输入图片路径（支持 JPG、PNG、BMP、GIF 等格式）
input_image = r"C:\Users\HP\Desktop\微信图片_20260506202659_3087_19.jpg"

# 输出PDF路径
output_pdf = r"D:\toolByTrae\输出文件.pdf"

# ========== 处理流程 ==========

# 第1步：打开图片
img = Image.open(input_image)

# 第2步：转换颜色模式（PDF不支持RGBA透明通道）
if img.mode == 'RGBA':
    # 如果有透明通道，创建白色背景并粘贴
    background = Image.new('RGB', img.size, (255, 255, 255))
    background.paste(img, mask=img.split()[3])  # 使用alpha通道作为遮罩
    img = background
elif img.mode != 'RGB':
    # 其他模式（如P、L、CMYK等）转换为RGB
    img = img.convert('RGB')

# 第3步：保存为PDF
img.save(output_pdf, 'PDF', resolution=100.0)

print(f"PDF转换完成: {output_pdf}")