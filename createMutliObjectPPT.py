from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
import os

def create_ppt_with_blank_layout(output_path="blank_layout_ppt.pptx"):
    """
    基于空白母版（slide_layouts[6]）创建PPT，仅封面用标题版式
    """
    try:
        prs = Presentation()

        # ===================== 1. 封面页（仍用标题版式 slide_layouts[0]） =====================
        slide_layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(slide_layout)
        
        # 封面标题
        title = slide.shapes.title
        title.text = "Python-PPTX 空白母版示例"
        title.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        title.text_frame.paragraphs[0].font.size = Pt(32)
        title.text_frame.paragraphs[0].font.color.rgb = RGBColor(22, 66, 110)
        
        # 封面副标题
        subtitle = slide.placeholders[1]
        subtitle.text = "所有内容页基于空白母版制作\n完全手动布局文本/图片/表格/图表"
        subtitle.text_frame.paragraphs[0].font.size = Pt(18)

        # ===================== 2. 文本内容页（空白母版 slide_layouts[6]） =====================
        slide_layout = prs.slide_layouts[6]  # 空白母版
        slide = prs.slides.add_slide(slide_layout)
        
        # 手动添加标题文本框（位置：左1英寸，上0.5英寸，宽8英寸，高0.8英寸）
        title_left = Inches(1)
        title_top = Inches(0.5)
        title_width = Inches(8)
        title_height = Inches(0.8)
        title_box = slide.shapes.add_textbox(title_left, title_top, title_width, title_height)
        title_tf = title_box.text_frame
        title_tf.text = "文本内容示例（空白母版）"
        # 设置标题样式
        title_para = title_tf.paragraphs[0]
        title_para.font.size = Pt(24)
        title_para.font.bold = True
        title_para.alignment = PP_ALIGN.LEFT
        
        # 手动添加正文文本框（位置：左1英寸，上1.5英寸，宽8英寸，高3英寸）
        text_left = Inches(1)
        text_top = Inches(1.5)
        text_width = Inches(8)
        text_height = Inches(3)
        text_box = slide.shapes.add_textbox(text_left, text_top, text_width, text_height)
        text_tf = text_box.text_frame
        text_tf.clear()  # 清空默认空段落
        
        # 一级正文
        p = text_tf.add_paragraph()
        p.text = "1. 一级正文（主标题）"
        p.font.size = Pt(20)
        p.font.bold = True
        
        # 二级正文（缩进）
        p = text_tf.add_paragraph()
        p.text = "   1.1 二级正文（子项1）"
        p.font.size = Pt(16)
        p.level = 1
        
        # 三级正文
        p = text_tf.add_paragraph()
        p.text = "      1.1.1 三级正文（子项1的子项）"
        p.font.size = Pt(14)
        p.level = 2
        p.font.color.rgb = RGBColor(150, 0, 0)

        # ===================== 3. 图片页（空白母版 slide_layouts[6]） =====================
        slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(slide_layout)
        
        # 手动添加标题
        title_box = slide.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(0.8))
        title_tf = title_box.text_frame
        title_tf.text = "图片插入示例（空白母版）"
        title_tf.paragraphs[0].font.size = Pt(24)
        title_tf.paragraphs[0].font.bold = True
        
        # 插入图片（手动指定位置：左1英寸，上1.5英寸，宽6英寸，高4英寸）
        img_path = "./imgs/cat.jpeg"  # 替换为你的图片路径
        if os.path.exists(img_path):
            img_left = Inches(1)
            img_top = Inches(1.5)
            img_width = Inches(6)
            img_height = Inches(4)
            slide.shapes.add_picture(img_path, img_left, img_top, width=img_width, height=img_height)
        else:
            print(f"⚠️  警告：未找到图片文件 {img_path}，跳过图片插入")

        # ===================== 4. 表格页（空白母版 slide_layouts[6]） =====================
        slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(slide_layout)
        
        # 手动添加标题
        title_box = slide.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(0.8))
        title_tf = title_box.text_frame
        title_tf.text = "表格插入示例（空白母版）"
        title_tf.paragraphs[0].font.size = Pt(24)
        title_tf.paragraphs[0].font.bold = True
        
        # 创建表格（手动指定位置：左1英寸，上1.5英寸，宽8英寸，高2英寸）
        table_rows = 4
        table_cols = 3
        table_left = Inches(1)
        table_top = Inches(1.5)
        table_width = Inches(8)
        table_height = Inches(2)
        table = slide.shapes.add_table(table_rows, table_cols, table_left, table_top, table_width, table_height).table
        
        # 填充表格数据
        table.cell(0, 0).text = "姓名"
        table.cell(0, 1).text = "部门"
        table.cell(0, 2).text = "业绩（万元）"
        table.cell(1, 0).text = "张三"
        table.cell(1, 1).text = "销售部"
        table.cell(1, 2).text = "85"
        table.cell(2, 0).text = "李四"
        table.cell(2, 1).text = "技术部"
        table.cell(2, 2).text = "92"
        table.cell(3, 0).text = "王五"
        table.cell(3, 1).text = "市场部"
        table.cell(3, 2).text = "78"
        
        # 设置标题行背景色
        for col in range(table_cols):
            table.cell(0, col).fill.solid()
            table.cell(0, col).fill.fore_color.rgb = RGBColor(230, 230, 230)

        # ===================== 5. 图表页（空白母版 slide_layouts[6]） =====================
        slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(slide_layout)
        
        # 手动添加标题
        title_box = slide.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(0.8))
        title_tf = title_box.text_frame
        title_tf.text = "图表插入示例（空白母版）"
        title_tf.paragraphs[0].font.size = Pt(24)
        title_tf.paragraphs[0].font.bold = True
        
        # 准备图表数据
        chart_data = ChartData()
        chart_data.categories = ["1月", "2月", "3月", "4月", "5月"]
        chart_data.add_series("销售部", (120, 150, 130, 180, 200))
        chart_data.add_series("技术部", (80, 90, 85, 100, 110))
        
        # 插入柱状图（手动指定位置：左1英寸，上1.5英寸，宽8英寸，高4英寸）
        chart_left = Inches(1)
        chart_top = Inches(1.5)
        chart_width = Inches(8)
        chart_height = Inches(4)
        slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            chart_left, chart_top, chart_width, chart_height,
            chart_data
        )

        # 保存PPT
        prs.save(output_path)
        
        # 验证生成结果
        if os.path.exists(output_path):
            print(f"✅ PPT生成成功！文件路径：{os.path.abspath(output_path)}")
            return True
        else:
            print("❌ PPT生成失败，未找到文件")
            return False

    except Exception as e:
        print(f"❌ 生成PPT出错：{str(e)}")
        return False

if __name__ == "__main__":
    create_ppt_with_blank_layout()