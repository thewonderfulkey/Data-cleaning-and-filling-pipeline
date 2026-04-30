import pandas as pd
from openpyxl import load_workbook

# 读取要写入的excel文件(路径需要改动)
excel_file = input("输入要写入的excel文件路径（例如：D:\Projects\Exel_DataChange\班级看板和pcl文件夹\班级看板）：") + ".xlsx"
workbook = load_workbook(excel_file)
worksheet = workbook[workbook.sheetnames[0]]

# 获取要写入的excel表格的全部学生姓名, 实境口语的班级名称, 以及所有班级的班号
student_list = []
Speaking_class_list = []
class_numbers = []
for cell in worksheet['A']:
    if cell.value is None:
        continue
    elif '班级情况看板' in cell.value:
        if '实境口语' in cell.value:
            Speaking_class_list.append(cell.value.strip())
        class_numbers.append(cell.value.split(' ')[0].strip())
    elif cell.value != '学生姓名':
        student_list.append(cell.value.strip())

# 读取清洗后的考勤csv文件：washed_attendance
Attendance_csv_file = r'D:/Projects/Exel_DataChange/清洗好的数据/washed_attendance.csv'
Attendance_csv_data = pd.read_csv(Attendance_csv_file)

# 读取清洗好的词测数据
Vocabulary_csv_file = r'D:/Projects/Exel_DataChange/清洗好的数据/washed_vocabulary.csv'
Vocabulary_csv_data = pd.read_csv(Vocabulary_csv_file)

# 创建一个字典，用于存放每个班的学生考勤情况
attendance_dict = {}
for index, row in Attendance_csv_data.iterrows():
    if row['班号'] in class_numbers and row['学生姓名'] in student_list:
        if row['班号'] not in attendance_dict:
            attendance_dict[row['班号']] = {}
        attendance_dict[row['班号']][row['学生姓名']] = row['最终考勤情况']

# 填写考勤情况
for row in worksheet.iter_rows(max_col=4):
    student_name = row[0].value
    class_number = row[1].value if len(row) > 1 else None  # 假设班级号在第二列
    if student_name in student_list and class_number in attendance_dict and row[3].value is None:
        attendance_str = attendance_dict[class_number].get(student_name, None)
        if attendance_str is not None:
            # 分割字符串，并跳过值为0的行
            attendance_lines = []
            has_non_zero = False  # 标记是否有非0的记录
            for line in attendance_str.split('\n'):
                line = line.strip()
                if line and '0' not in line.split('：')[1].strip():  # 确保有“：”并且值不为0
                    attendance_lines.append(line)
                    has_non_zero = True  # 发现非0记录
            # 如果没有非0的记录，至少保留一条记录
            if not has_non_zero and attendance_str:
                for line in attendance_str.split('\n'):
                    line = line.strip()
                    if line:
                        attendance_lines.append(line)
                        break  # 只保留第一条记录
            # 重新组合字符串，每个条目后加一个换行符
            attendance_str = '\n'.join(attendance_lines)
            row[3].value = attendance_str  # 将处理后的考勤情况写入第四列

# 保存修改后的excel文件
workbook.save(filename=input("输入要保存的excel文件路径（例如：D:\Projects\Exel_DataChange\最终看板）：") + ".xlsx")
print("数据填充完成！")
