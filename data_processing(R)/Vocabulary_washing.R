require(tidyverse)
require(readxl)
require(stringi)


args <- commandArgs(trailingOnly = TRUE)
excel文件名 <- args[1]

# excel文件名 <- readline(prompt = "请输入excel文件名（例如班级看板）：")
excel路径 <- paste0("D:/Projects/Exel_DataChange/班级看板和pcl文件夹/", excel文件名, ".xlsx")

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



# 筛选出所有的标准学员姓名
Excel_学员姓名 <- first_column_data[!grepl("班级情况看板", first_column_data) &
                                  !grepl("学生姓名", first_column_data) &
                                  !grepl("看板说明", first_column_data) &
                                  !is.na(first_column_data)]

# 去掉重复的学生姓名
Excel_学员姓名 <- unique(Excel_学员姓名)

# 筛选出所有的班级
Excel_所有班级 <- first_column_data[grepl("班级情况看板", first_column_data)]

# 删掉所有实境口语的班名
Excel_所有非口语班级 <- Excel_所有班级[!grepl("实境口语", Excel_所有班级)]

# 获取所有非口语班号
Excel_所有非口语班号 <- character()
for (非口语班级 in Excel_所有非口语班级){
  class_number <- strsplit(非口语班级, " ")[[1]][1]
  Excel_所有非口语班号 <- c(Excel_所有非口语班号, class_number)
}


# 提取后四位班号方便搜索
Excel_所有非口语班号后四位 <- character()
for (class_number in Excel_所有非口语班号) {
  # 提取班号的后四位
  last_four_digits <- substr(class_number, nchar(class_number) - 3, nchar(class_number))
  # 将后四位添加到Excel_班号后四位向量中
  Excel_所有非口语班号后四位 <- c(Excel_所有非口语班号后四位, last_four_digits)
}






# 导入班课信息收集文件夹
excel_files <- c(list.files("D:/Projects/Exel_DataChange/班课信息收集文件夹/班课信息收集", pattern = "\\.xlsx$", full.names = TRUE),
                 list.files("D:/Projects/Exel_DataChange/班课信息收集文件夹/班课信息收集", pattern = "\\.xls$", full.names = TRUE))

# 筛选出excel_files中所有含有Excel_班号后四位的文件
correct_files <- character()
for (班号后四位 in Excel_所有非口语班号后四位) {
  pattern <- paste0(班号后四位)
  matching_files <- grep(pattern, excel_files, value = TRUE)
  correct_files <- c(correct_files, matching_files)
}


# 将所有的文件保存在“所有词测数据”里
# 初始化一个空的数据框，用于存储所有文件的数据
所有词测数据 <- data.frame()

# 循环遍历所有Excel文件
for (file in correct_files) {
  # 读取当前Excel文件
  df <- read_excel(file)
  
  # 将当前文件的数据添加到所有词测数据中
  # 如果所有词测数据是空的，则直接赋值，否则使用bind_rows来合并
  if (nrow(所有词测数据) == 0) {
    所有词测数据 <- df
  } else {
    所有词测数据 <- bind_rows(所有词测数据, df)
  }
}


# 转变时间格式
所有词测数据 <- 所有词测数据 %>% 
  gather(key = 日期, value = 词测成绩, -c(班级编码, 班级名称, 学员姓名, 学管)) %>% 
  drop_na(学员姓名) %>% 
  drop_na(日期)



所有词测数据$日期 <- as.Date(as.numeric(所有词测数据$日期), origin = "1899-12-30")





# 清洗处理数据
所有词测数据 <- 所有词测数据 %>%
  filter(!词测成绩 %in% c("停课", "退班", "退费", "非在班学生")) %>%
  mutate(词测成绩 = recode(词测成绩,
                       "请假" = "未提交",
                       "请假未测" = "未提交",
                       "未测" = "未提交",
                       "线上未测" = "未提交",
                       "未带" = "未提交",
                       "线上" = "未提交",
                       "未测（插班）" = "/",
                       "插班首周" = "/",
                       "插班未测" = "/",
                       "插班不用测" = "/",
                       "下次测" = "/",
                       "改期" = "/"))

最小日期 <- args[2]
最大日期 <- args[3]
# 最小日期 <- readline(prompt = "请输入词测时间的最小日期（例如：2024-12-9）：")
# 最大日期 <- readline(prompt = "请输入词测时间的最大日期（例如：2024-12-15）：")
# 选出特定时间数据
Given_time_vocabulary <- filter(所有词测数据, 日期 >= 最小日期 & 日期 <= 最大日期)




# 更正学生姓名错别字
# 将学员姓名中同时存在中文和字母（数字）的数据修改正常
filter_chinese_alnum <- function(x) {
  # 检测中文字符
  has_chinese <- sapply(x, function(s) stri_detect_regex(s, "[\u4e00-\u9fa5]"))
  # 检测字母
  has_letter <- sapply(x, function(s) grepl("[a-zA-Z]", s))
  # 检测数字
  has_number <- sapply(x, function(s) grepl("[0-9]", s))
  
  # 满足所有条件
  has_all <- (has_chinese & has_letter) | (has_chinese & has_number)
  
  return(has_all)
}

# 使用filter_chinese_alnum函数筛选出含有中文字符的学员姓名
incorrect_name <- Given_time_vocabulary$学员姓名[filter_chinese_alnum(Given_time_vocabulary$学员姓名)]

# 删除学员姓名中的字母和数字
correct_name <- gsub("[a-zA-Z0-9]", "", incorrect_name)

# 将清洗后的数据放回Given_time_vocabulary中
Given_time_vocabulary$学员姓名[filter_chinese_alnum(Given_time_vocabulary$学员姓名)] <- correct_name


# 去掉所有没词测成绩的
Given_time_vocabulary <- Given_time_vocabulary %>% 
  filter(!is.na(Given_time_vocabulary$词测成绩))


# 选出学员姓名和词测成绩，写入csv文件
Given_time_vocabulary <- Given_time_vocabulary %>% 
  rename(学生姓名 = 学员姓名) %>% 
  rename(班号 = 班级编码) %>%
  select(班号, 学生姓名, 词测成绩)

# 修正错别字
Given_time_vocabulary <- Given_time_vocabulary %>% 
  mutate(学生姓名 = recode(Given_time_vocabulary$学生姓名,
                       "刘施序" = "刘施旭",
                       "王露研" = "王露妍"))




write.csv(Given_time_vocabulary, file = "D:/Projects/Exel_DataChange/清洗好的数据/washed_vocabulary.csv", row.names = FALSE)
