from pptx import Presentation
import os

ppt_path = r"c:\Users\13691\Documents\资料\01培训项目\11-GPKJ\02-大模型全栈开发实战\2-5\项目代码\5-系统整合、效果评测与云端部署-v3.pptx"

if not os.path.exists(ppt_path):
    print("文件不存在")
    exit(1)

p = Presentation(ppt_path)
out_path = r"c:\Users\13691\Documents\资料\01培训项目\11-GPKJ\02-大模型全栈开发实战\2-5\项目代码\ppt_content.txt"

with open(out_path, "w", encoding="utf-8") as f:
    f.write(f"总页数: {len(p.slides)}\n\n")
    for i, slide in enumerate(p.slides):
        f.write(f"=== 第 {i+1} 页 ===\n")
        for shape in slide.shapes:
            if hasattr(shape, 'text') and shape.text.strip():
                f.write(shape.text.strip() + "\n")
        f.write("\n")

print("已导出到 ppt_content.txt")
