import pandas as pd
from openpyxl import load_workbook
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor

# 读取已经填写好的excel表格
Final_excel_file = r"D:/Projects/Exel_DataChange/最终看板.xlsx"
workbook = load_workbook(Final_excel_file)
worksheet = workbook[workbook.sheetnames[0]]

# 获取要写入的excel表格的全部学生姓名
first_column = worksheet['A']
student_list = []
for cell in first_column:
    if (cell.value is not None) and (('班级情况看板' in cell.value) or ('看板说明' in cell.value)):
        continue 
    if (cell.value is None): 
        continue
    if (cell.value != '学生姓名'): 
        student_list.append(cell.value.strip()) 

# 获取目标excel文件的所有班级的班号
class_numbers = []
for cell in first_column:
    if cell.value is None:
        continue
    elif "班级情况看板" in cell.value:
        class_numbers.append(cell.value.split(' ')[0].strip())
    else:
        continue

ppt_path = r"D:/Projects/Exel_DataChange/PPT写手/综合看板.pptx"
presentation = Presentation(ppt_path)



# 填写ppt文件
beginning_date = input("请输入综合评价开始的日期（例如：11月11日）：")
ending_date = input("请输入综合评价结束的日期（例如：11月17日）：")




current_slide_index = 0

for class_number in class_numbers:
    # 遍历工作表获取学生评价
    for row in worksheet.iter_rows():
        if row[0].value is not None and class_number in row[0].value:
            # 初始化学生列表
            excellent_students = []
            good_students = []
            improving_students = []
            fighting_students = []
            for sub_row in worksheet.iter_rows(min_row=row[0].row+2):
                if sub_row[0].value and "看板说明" in sub_row[0].value:
                    break
                if sub_row[0].value in student_list:
                    if sub_row[5].value == "优秀":
                        excellent_students.append(sub_row[0].value)
                    elif sub_row[5].value == "良好":
                        good_students.append(sub_row[0].value)
                    elif sub_row[5].value == "待改进":
                        improving_students.append(sub_row[0].value)
                    elif sub_row[5].value == "继续加油":
                        fighting_students.append(sub_row[0].value)

            # 在PPT中填写每个班级的学生评价
            slide = presentation.slides[current_slide_index]  # 获取当前幻灯片
            slide_filled = False  # 标记当前幻灯片是否已经填写

            for shape in slide.shapes:
                if shape.has_text_frame:
                    if "11月11日" in shape.text:
                        shape.text = beginning_date
                    elif "11月17日" in shape.text:
                        shape.text = ending_date
                    elif "优秀" in shape.text:
                        shape.text = "、".join(excellent_students) if excellent_students else "本周无优秀学员"
                    elif "良好" in shape.text:
                        shape.text = "、".join(good_students) if good_students else "本周无良好学员"
                    elif "待改进" in shape.text:
                        shape.text = "、".join(improving_students) if improving_students else "本周无待改进学员"
                    elif "继续加油" in shape.text:
                        shape.text = "、".join(fighting_students) if fighting_students else "本周无继续加油学员"

            # 当前幻灯片填写完毕，准备填写下一个班级的信息
            current_slide_index += 1  # 移动到下一个幻灯片
            break  # 跳出当前班级信息的循环，继续下一个班级




# 设置文本字体样式和阴影效果
for slide in presentation.slides:
    for shape in slide.shapes:
        if shape.has_text_frame:
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    if beginning_date in run.text or ending_date in run.text:
                        run.font.name = '方正兰亭特黑_SC'
                        run.font.size = Pt(36)
                        run.font.color.rgb = RGBColor(255, 255, 255)  # 设置为白色
                        run.font.bold = True
                        run.font.shadow = True
                    elif "至" in run.text:
                        run.font.name = '方正兰亭特黑_SC'
                        run.font.size = Pt(12)
                        run.font.color.rgb = RGBColor(255, 255, 255)  # 设置为白色
                    else:
                        run.font.name = '微软雅黑'
                        run.font.size = Pt(10)
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        run.font.bold = True
                    


# 记录要删除的幻灯片索引
slides_to_delete = []

# 检查每个幻灯片
for index, slide in enumerate(presentation.slides):
    have_excellent_students = False
    have_good_students = False
    have_improving_students = False
    have_fighting_students = False
    
    # 检查幻灯片中的每个形状
    for shape in slide.shapes:
        if shape.has_text_frame:
            text = shape.text
            if "本周无优秀学员" in text:
                have_excellent_students = True
            if "本周无良好学员" in text:
                have_good_students = True
            if "本周无待改进学员" in text:
                have_improving_students = True
            if "本周无继续加油学员" in text:
                have_fighting_students = True

    # 如果所有条件都满足，则记录此幻灯片的索引
    if have_excellent_students and have_good_students and have_improving_students and have_fighting_students:
        slides_to_delete.append(index)

# 删除记录的幻灯片，注意要从后往前删除以避免索引变化
for index in reversed(slides_to_delete):
    sldId = presentation.slides._sldIdLst[index]
    presentation.slides._sldIdLst.remove(sldId)







presentation.save(r"D:/Projects/Exel_DataChange/综合看板.pptx")
