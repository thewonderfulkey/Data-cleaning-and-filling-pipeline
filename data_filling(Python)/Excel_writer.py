import pandas as pd
from openpyxl import load_workbook


# 读取要写入的excel文件(路径需要改动)
excel_file = input("输入要写入的excel文件路径（例如：D:\Projects\Exel_DataChange\班级看板和pcl文件夹\班级看板）：") + ".xlsx"
workbook = load_workbook(excel_file)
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


# 获取目标excel文件的所有实境口语的班级名称
Speaking_class_list = []
for cell in first_column:
    if cell.value is None:
        continue
    elif "班级情况看板" in cell.value and "实境口语" in cell.value:
        Speaking_class_list.append(cell.value.strip())
    else:
        continue

# 获取目标excel文件的所有班级的班号
class_numbers = []
for cell in first_column:
    if cell.value is None:
        continue
    elif "班级情况看板" in cell.value:
        class_numbers.append(cell.value.split(' ')[0].strip())
    else:
        continue


# 读取清洗后的考勤csv文件：washed_attendance
Attendance_csv_file = r'D:/Projects/Exel_DataChange/清洗好的数据/washed_attendance.csv'
Attendance_csv_data = pd.read_csv(Attendance_csv_file)


# 读取清洗好的词测数据
Vocabulary_csv_file = r'D:/Projects/Exel_DataChange/清洗好的数据/washed_vocabulary.csv'
Vocabulary_csv_data = pd.read_csv(Vocabulary_csv_file)























"""
# 填写考勤情况
for class_number in class_numbers:
    correct_dict = {}
    # 遍历csv文件，将每个班的学生确认下来
    for index, row in Attendance_csv_data.iterrows():
        # 筛选出class_number对应的数据
        if row['班号'] == class_number and row['学生姓名'] in student_list:
            # 将学生姓名作为键，考勤情况作为值存入字典
            correct_dict[row['学生姓名']] = row['最终考勤情况']
    
    # 将correct_dict中学生姓名的考勤情况填写进excel表格对应学生的单元格内
    for row in worksheet.iter_rows(max_col=4):
        student_name = row[0].value
        if student_name in correct_dict and row[3].value is None:  # 检查学生姓名是否在字典中且第四列的值是否为空
            # 获取考勤情况字符串，并去除其中的多余换行
            attendance_str = correct_dict.pop(student_name, None)
            if attendance_str is not None:
                # 分割字符串，并跳过值为0的行
                attendance_lines = []
                has_non_zero = False  # 标记是否有非0的记录
                for line in attendance_str.split('\n'):
                    line = line.strip()
                    if line:  # 检查行是否不为空
                        parts = line.split('：')
                        if len(parts) > 1 and '0' not in parts[1].strip():  # 确保有“：”并且值不为0
                            attendance_lines.append(line)
                            has_non_zero = True  # 发现非0记录
                # 如果没有非0的记录，至少保留一条记录
                if not has_non_zero and attendance_str:
                    # 找到第一条非空记录，并保留它
                    for line in attendance_str.split('\n'):
                        line = line.strip()
                        if line:
                            attendance_lines.append(line)
                            break  # 只保留第一条记录
                # 重新组合字符串，每个条目后加一个换行符
                attendance_str = '\n'.join(attendance_lines)
            row[3].value = attendance_str  # 将处理后的考勤情况写入第四列
            # 注意：这里不再删除字典中的条目，因为我们只写入空单元格
"""


















"""
# 填写词测成绩
for class_number in class_numbers:
    correct_dict = {}
    # 遍历CSV文件，将每个班的学生确认下来
    for index, row in Vocabulary_csv_data.iterrows():
        # 筛选出class_number对应的数据
        if row['班号'] == class_number:
            # 将班号和姓名的组合作为键(学生唯一标识符)，考勤情况作为值存入字典
            key = (row['班号'], row['学生姓名'])
            correct_dict[key] = row['词测成绩']
    
    # 遍历整个Excel工作表
    for row in worksheet.iter_rows():
        # 如果遍历到该班号
        if row[0].value is not None and class_number in row[0].value:
            # 从这一行的下面第二行开始遍历
            for sub_row in worksheet.iter_rows(min_row=row[0].row+2):
                # 如果遇到含有“看板说明”的单元格，则退出循环
                if sub_row[0].value and "看板说明" in sub_row[0].value:
                    break
                # 如果没遇到就填写词测成绩
                student_name = sub_row[0].value.strip()
                key = (class_number, student_name)
                # 检查当前行的学生是否存在于正确答案字典中且其词测成绩未填写
                if key in correct_dict:
                    # 获取词测成绩
                    Vocabulary_value = correct_dict.pop(key, None)
                    if Vocabulary_value is not None:
                        try:
                            Vocabulary_value = float(Vocabulary_value)
                        except ValueError:  # 使用更具体的异常
                            pass  # 如果转换失败，保持原值
                        if isinstance(Vocabulary_value, float):
                            # 使用round()函数确保正确的百分比转换
                            Vocabulary_value = str(round(Vocabulary_value * 100)) + "%"
                        else:
                            Vocabulary_value = Vocabulary_value
                    if sub_row[2].value is None:  # 如果第3列为空，则写入词测成绩
                        sub_row[2].value = Vocabulary_value
                else:
                    sub_row[2].value = None
                
# 删除实境口语班的词测成绩
# 遍历worksheet的每一行
for index, row in enumerate(worksheet.iter_rows()):
    # 检查当前行的第一个单元格是否包含在实境口语班列表中
    if row[0].value in Speaking_class_list:
        # 从该行的下面第二行开始删除词测成绩
        for sub_row in worksheet.iter_rows(min_row=index+3, max_col=3):
            # 如果遇到含有“看板说明”的单元格，则退出循环
            if sub_row[0].value and "看板说明" in sub_row[0].value:
                break
            # 清空第三列的值
            sub_row[2].value = None

# 填补空缺
# 遍历worksheet的每一行
for class_number in class_numbers:
    for row in worksheet.iter_rows():
        # 检查当前行的第一个单元格是否包含在班级列表中
        if row[0].value is not None and class_number in row[0].value:
            excel_dict = {}
            # 从该行的下面第二行开始读取词测成绩
            for sub_row in worksheet.iter_rows(min_row=row[0].row+2):
                # 如果遇到含有“看板说明”的单元格，则退出循环
                if sub_row[0].value and "看板说明" in sub_row[0].value:
                    break
                # 读取词测成绩并存入字典
                excel_dict[sub_row[0].value] = sub_row[2].value
            
            # 检查该字典中所有词测成绩是否都为None
            if all(value is None for value in excel_dict.values()):
                # 如果所有成绩都为None，则跳过该字典
                continue
            else:
                # 如果不是所有成绩都为None，则将所有None成绩替换为“未提交”
                for student_name in excel_dict:
                    if excel_dict[student_name] is None:
                        excel_dict[student_name] = "未提交"
                        for row in worksheet.iter_rows():
                            if row[0].value is not None and row[2].value is None and row[0].value in excel_dict:
                                row[2].value = excel_dict[row[0].value]
"""





















# 填写综合评价
# 填写最后一栏：综合评价
vocabulary = 0
attendance = 0
homework = 0

for row in worksheet.iter_rows(max_col=6):
    if row[0].value in student_list:  # 如果当前行的第一列的值在学生姓名列表中
        # 判断词测是否通过
        if row[2].value is not None and row[2].value != "/":
            value_str = str(row[2].value).replace('%', '').strip()  # 去掉百分号，并去除空格
            if "未提交" in value_str:
                vocabulary = 1
            else:
                try:
                    numeric_value = float(value_str)  # 尝试将字符串转换为浮点数
                    if numeric_value < 70:  # 假设70分以下为未通过
                        vocabulary = 1
                    else:
                        vocabulary = 2
                except ValueError:
                    vocabulary = 0  # 如果转换失败，设置为0
        else:
            vocabulary = 0
        
        # 判断班级考勤是否通过
        if row[3].value is not None:
            if "未打卡" in str(row[3].value) or "迟到" in str(row[3].value):
                attendance = 1
            else:
                attendance = 2
        else:
            attendance = 0
        
        # 判断作业提交是否通过
        if row[4].value is not None and row[4].value != "科目首课，暂无作业检查":
            if "未提交" in str(row[4].value) or "未全部提交" in str(row[4].value) or "补交" in str(row[4].value):
                homework = 1
            else:
                homework = 2
        else:
            homework = 0
        
        # 获取综合表现
        if vocabulary != 0 and attendance != 0 and homework != 0:
            General_evaluation_score = vocabulary + attendance + homework
            if General_evaluation_score >= 3:
                if General_evaluation_score == 6:
                    row[5].value = "优秀"
                elif General_evaluation_score == 5:
                    row[5].value = "良好"
                elif General_evaluation_score == 4:
                    row[5].value = "待改进"
                elif General_evaluation_score == 3:
                    row[5].value = "继续加油" 
        else:
            row[5].value = None
    else:
        continue





















# 保存修改后的excel文件
workbook.save(filename = input("输入要保存的excel文件路径（例如：D:\Projects\Exel_DataChange\最终看板）：") + ".xlsx")
