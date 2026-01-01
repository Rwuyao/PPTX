# 导入python-pptx库中的Presentation类，用于创建/操作PPT文档
from pptx import Presentation
# 导入os库，用于检查文件是否创建成功（可选，但提升代码健壮性）
import os

def create_blank_ppt(output_path="./blank_presentation.pptx"):
    """
    创建一个空白的PPT文档
    :param output_path: 生成的PPT文件保存路径，默认名为blank_presentation.pptx
    :return: 布尔值，True表示创建成功，False表示失败
    """
    try:
        # 1. 创建Presentation实例，不传参数时默认生成空白PPT（包含1张空白幻灯片）
        prs = Presentation()
        
        # 2. 保存PPT文件到指定路径
        prs.save(output_path)
        
        # 3. 验证文件是否成功创建
        if os.path.exists(output_path):
            print(f"✅ 空白PPT已成功创建！文件路径：{os.path.abspath(output_path)}")
            return True
        else:
            print("❌ PPT文件创建失败，未找到生成的文件")
            return False
    
    except Exception as e:
        # 捕获并打印异常，方便排查问题
        print(f"❌ 创建PPT时出错：{str(e)}")
        return False

# 程序主入口
if __name__ == "__main__":
    # 调用函数创建空白PPT，可修改output_path自定义保存路径/文件名
    create_blank_ppt()