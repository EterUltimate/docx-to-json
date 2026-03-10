import json
from docx import Document
from docx.shared import Pt
import os

def parse_word_to_tree(file_path, output_path='output.json'):
    """
    读取 Word 文档，根据缩进层级构建树形 JSON。

    逻辑说明：
    1. 遍历所有段落。
    2. 获取段落的左侧缩进值 (left_indent)。
    3. 如果缩进值为 0 (或非常小)，视为【主条目】。
    4. 如果缩进值大于阈值，视为【子条目】，挂载到最近的一个主条目下。
    """

    if not os.path.exists(file_path):
        print(f"错误：文件 '{file_path}' 不存在。")
        return

    doc = Document(file_path)

    # 存储最终结果的列表
    tree_structure = []

    # 临时变量，指向当前正在处理的主条目对象
    current_parent = None

    # 阈值设置：Word 中默认缩进单位是 EMU (English Metric Units)
    # 通常 15pt 左右的缩进会被视为子列表。这里设置一个容错值，比如 200000 EMU (约 14pt)
    # 如果您的文档缩进非常小，可以调低这个值 (例如 50000)
    INDENT_THRESHOLD = 100000

    print(f"正在解析文件：{file_path} ...")

    for para in doc.paragraphs:
        text = para.text.strip()

        # 跳过空行
        if not text:
            continue

        # 获取左侧缩进值 (EMU)
        # 注意：有些样式可能没有直接设置 left_indent，而是通过样式定义，
        # 这里主要检测直接格式设置的缩进。如果全是样式控制，可能需要更复杂的解析。
        left_indent = para.paragraph_format.left_indent

        # 兼容处理：如果 left_indent 为 None，视为 0
        if left_indent is None:
            level_indent = 0
        else:
            level_indent = int(left_indent)

        # 判断层级
        if level_indent <= INDENT_THRESHOLD:
            # --- 这是一个主条目 ---
            new_node = {
                "title": text,
                "children": []
            }
            tree_structure.append(new_node)
            current_parent = new_node  # 更新当前父节点指针
            # print(f"[主] {text}") # 调试用

        else:
            # --- 这是一个子条目 ---
            child_node = {
                "title": text,
                "children": [] # 如果需要支持更深层级（孙条目），递归逻辑类似
            }

            if current_parent is not None:
                current_parent["children"].append(child_node)
                # print(f"  [子] {text}") # 调试用
            else:
                # 异常情况：文档开头就是子条目，没有父条目
                # 策略：将其作为顶级条目处理，或者警告
                print(f"警告：发现孤立的子条目 '{text}'，已提升为顶级条目。")
                tree_structure.append(child_node)

    # 写入 JSON 文件
    try:
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(tree_structure, f, ensure_ascii=False, indent=4)
        print(f"\n成功！树形 JSON 已保存至：{output_path}")
        print(f"共提取主条目：{len(tree_structure)} 个")

        # 简单统计子条目数量
        total_children = sum(len(item['children']) for item in tree_structure)
        print(f"共提取子条目：{total_children} 个")

    except Exception as e:
        print(f"保存文件时出错：{e}")

if __name__ == "__main__":
    # === 配置区域 ===
    # 请在这里修改您的 Word 文件名
    input_file = "input.docx"  # 替换为您的实际文件名

    # 输出文件名
    output_file = "result_tree.json"

    # 运行转换
    # 如果文件不在当前目录，请填写绝对路径，例如 r"C:\Users\Name\Documents\report.docx"
    if os.path.exists(input_file):
        parse_word_to_tree(input_file, output_file)
    else:
        print(f"未找到文件 '{input_file}'，请确保文件在当前目录下或修改代码中的路径。")
        print("示例用法：将您的 word 文档重命名为 input.docx 并放在此脚本同级目录下运行。")