import customtkinter as ctk
import tkinter.filedialog as fd
import tkinter.messagebox as msg
import json
import os
from docx import Document

# 设置外观模式 (System, Dark, Light)
ctk.set_appearance_mode("Dark")
# 设置主题颜色 (blue, green, dark-blue)
ctk.set_default_color_theme("blue")

class DocxToJsonApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        # 窗口基本设置
        self.title("Docx 转 Json 转换器")
        self.geometry("900x600")
        self.resizable(False, False)

        # 布局配置：两列 (左侧控制区，右侧预览区)
        self.grid_columnconfigure(0, weight=0) # 左侧固定宽度
        self.grid_columnconfigure(1, weight=1) # 右侧自适应宽度
        self.grid_rowconfigure(0, weight=1)

        # --- 左侧控制面板 ---
        self.left_frame = ctk.CTkFrame(self, width=250, corner_radius=0)
        self.left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=10)

        # 配置左侧框架内部的行权重
        # row 0-3: 固定高度
        # row 4: 弹性空间 (把按钮挤到底部)
        # row 5: 固定高度 (放保存按钮)
        self.left_frame.grid_rowconfigure(4, weight=1)

        # 标题
        self.lbl_title = ctk.CTkLabel(self.left_frame, text="操作面板", font=ctk.CTkFont(size=20, weight="bold"))
        self.lbl_title.grid(row=0, column=0, pady=20, padx=20, sticky="w")

        # 选择文件按钮
        self.btn_select = ctk.CTkButton(self.left_frame, text="1. 选择 Docx 文件", command=self.select_file, height=40)
        self.btn_select.grid(row=1, column=0, pady=10, padx=20, sticky="ew")

        # 文件路径标签
        self.lbl_path = ctk.CTkLabel(self.left_frame, text="未选择文件", text_color="gray", wraplength=200, justify="left")
        self.lbl_path.grid(row=2, column=0, pady=5, padx=20, sticky="w")

        # 转换按钮
        self.btn_convert = ctk.CTkButton(self.left_frame, text="2. 开始转换", command=self.convert_to_json, height=40, state="disabled")
        self.btn_convert.grid(row=3, column=0, pady=20, padx=20, sticky="ew")

        # 【修正点】弹性占位行 (row 4)，用于把下面的按钮顶到底部
        # 不需要放任何控件，只需要 grid_rowconfigure(4, weight=1) 生效即可

        # 保存按钮 (放在 row 5)
        self.btn_save = ctk.CTkButton(self.left_frame, text="3. 保存 Json", command=self.save_json, height=40, state="disabled")
        # 去掉了错误的 side="bottom" 参数
        self.btn_save.grid(row=5, column=0, pady=10, padx=20, sticky="ew")

        # --- 右侧预览区域 ---
        self.right_frame = ctk.CTkFrame(self, corner_radius=10)
        self.right_frame.grid(row=0, column=1, sticky="nsew", pady=10)

        self.lbl_preview = ctk.CTkLabel(self.right_frame, text="JSON 预览", font=ctk.CTkFont(size=16, weight="bold"))
        self.lbl_preview.pack(pady=10)

        # 文本框用于显示 JSON
        self.txt_preview = ctk.CTkTextbox(self.right_frame, font=("Consolas", 12))
        self.txt_preview.pack(fill="both", expand=True, padx=10, pady=10)

        # 内部变量
        self.current_file_path = None
        self.json_content = ""

    def select_file(self):
        """选择 .docx 文件"""
        file_path = fd.askopenfilename(
            title="选择 Word 文档",
            filetypes=[("Word Documents", "*.docx"), ("All Files", "*.*")]
        )
        if file_path:
            self.current_file_path = file_path
            # 显示文件名，避免路径太长
            file_name = os.path.basename(file_path)
            self.lbl_path.configure(text=f"已选: {file_name}", text_color="#4CAF50")
            self.btn_convert.configure(state="normal")
            self.txt_preview.delete("1.0", "end")
            self.json_content = ""
            self.btn_save.configure(state="disabled")

    def convert_to_json(self):
        """核心转换逻辑"""
        if not self.current_file_path:
            return

        try:
            doc = Document(self.current_file_path)
            full_text = []

            # 提取所有段落文本
            for para in doc.paragraphs:
                if para.text.strip(): # 忽略空行
                    full_text.append(para.text)

            # 构建字典结构
            data = {
                "source_file": os.path.basename(self.current_file_path),
                "paragraph_count": len(full_text),
                "content": full_text
            }

            # 转为 JSON 字符串
            self.json_content = json.dumps(data, ensure_ascii=False, indent=4)

            # 显示在右侧
            self.txt_preview.delete("1.0", "end")
            self.txt_preview.insert("1.0", self.json_content)

            self.btn_save.configure(state="normal")
            msg.showinfo("成功", "转换成功！\nJSON 已生成并在右侧预览。")

        except Exception as e:
            msg.showerror("错误", f"转换失败:\n{str(e)}")
            print(f"Error: {e}")

    def save_json(self):
        """保存 JSON 文件"""
        if not self.json_content:
            return

        # 默认保存路径与原文件同目录，文件名相同但后缀为 .json
        default_name = os.path.splitext(os.path.basename(self.current_file_path))[0] + ".json"
        default_dir = os.path.dirname(self.current_file_path)

        file_path = fd.asksaveasfilename(
            title="保存 JSON 文件",
            initialdir=default_dir,
            initialfile=default_name,
            defaultextension=".json",
            filetypes=[("JSON Files", "*.json"), ("All Files", "*.*")]
        )

        if file_path:
            try:
                with open(file_path, "w", encoding="utf-8") as f:
                    f.write(self.json_content)
                msg.showinfo("保存成功", f"文件已保存至:\n{file_path}")
            except Exception as e:
                msg.showerror("保存失败", f"无法写入文件:\n{str(e)}")

if __name__ == "__main__":
    app = DocxToJsonApp()
    app.mainloop()