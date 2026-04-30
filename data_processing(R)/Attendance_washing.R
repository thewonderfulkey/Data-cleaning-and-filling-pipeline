require(tidyverse)
require(readxl)
require(stringi)

args <- commandArgs(trailingOnly = TRUE)

pcl文件名 <- args[1]
excel文件名 <- args[2]

# pcl文件名 <- readline(prompt = "请输入pcl文件名（例如：pcl_2024-12-09-2024-12-15）：")
# excel文件名 <- readline(prompt = "请输入excel文件名（例如（班级看板）：")

pcl路径 <- paste0("D:/Projects/Exel_DataChange/班级看板和pcl文件夹/", pcl文件名, ".xlsx")
excel路径 <- paste0("D:/Projects/Exel_DataChange/班级看板和pcl文件夹/", excel文件名, ".xlsx")


# 导入原始数据表
Original_data <- read_excel(pcl路径)

# 定义一个函数来导入Excel文件的第一列数据
import_first_column <- function(file_path) {
  # 读取Excel文件
  data <- read_excel(file_path)
  
  # 获取第一列的名称
  first_column_name <- names(data)[1]
  
  # 提取第一列的数据
  first_column_data <- c(first_column_name, data[[first_column_name]])
  
  # 返回第一列数据
  return(first_column_data)
}


first_column_data <- import_first_column(excel路径)




# 筛选出所有的班级
Excel_所有班级 <- first_column_data[grepl("班级情况看板", first_column_data)]

# 获取所有班号
Excel_所有班号 <- character()
for (班级 in Excel_所有班级){
  class_number <- strsplit(班级, " ")[[1]][1]
  Excel_所有班号 <- c(Excel_所有班号, class_number)
}

# 过滤掉Original_data里所有班号不在Excel表格中的数据
Original_data <- Original_data[sapply(Original_data$班号, function(x) any(grepl(x, Excel_所有班号))), ]




# 将学员姓名中同时存在中文和字母（数字）的数据修改正常
filter_chinese_alnum <- function(x) {
  # 检测中文字符
  has_chinese <- sapply(x, function(s) stri_detect_regex(s, "[\u4e00-\u9fa5]"))
  # 检测字母
  has_letter <- sapply(x, function(s) grepl("[a-zA-Z]", s))
  # 检测数字
  has_number <- sapply(x, function(s) grepl("[0-9]", s))
  
  # 满足所有条件
  has_all <- (has_chinese & (has_letter | has_number))
  
  return(has_all)
}


# 使用filter_chinese_alnum函数筛选出含有中文字符的学员姓名
incorrect_name <- Original_data$学员姓名[filter_chinese_alnum(Original_data$学员姓名)]


# 删除学员姓名中的字母和数字
correct_name <- gsub("[a-zA-Z0-9]", "", incorrect_name)

# 将清洗后的数据放回Original_data中
Original_data$学员姓名[filter_chinese_alnum(Original_data$学员姓名)] <- correct_name




Original_data <- Original_data %>% 
  # 一致化三种考勤类型
  mutate(学员考勤 = if_else(grepl("迟", 学员考勤), "迟到", 学员考勤)) %>% 
  mutate(学员考勤 = recode(学员考勤, 
                       "已补录" = "未打卡",
                       "已点名" = "打卡")) %>% 
  # 统计考勤情况
  group_by(班号, 学员姓名) %>% 
  summarise(
    打卡次数 = sum(学员考勤 == "打卡"),
    迟到次数 = sum(学员考勤 == "迟到"),
    未打卡次数 = sum(学员考勤 == "未打卡")
  ) %>%
  mutate(最终考勤情况 = paste0(
    "打卡：", 打卡次数, "次", "\n",
    "迟到：", 迟到次数,  "次", "\n",
    "未打卡：", 未打卡次数, "次"
  )) %>%
  rename(学生姓名 = 学员姓名) %>%
  select(班号, 学生姓名, 最终考勤情况)


# 修改错别字
Original_data <- Original_data %>% 
  mutate(学生姓名 = recode(学生姓名,
                       "刘施序" = "刘施旭",
                       "王露研" = "王露妍"))



write.csv(Original_data, file = "D:/Projects/Exel_DataChange/清洗好的数据/washed_attendance.csv", row.names = FALSE)














