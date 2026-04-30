@echo off
setlocal


set R_EXE=D:\Projects\Exel_DataChange\数据处理（R）\R-Portable\App\R-Portable\bin\R.exe
set /p pcl文件名=请输入pcl文件名（例如：pcl_2024-12-09-2024-12-15）
set /p excel文件名=请输入需要填写的excel文件名（例如：班级看板）


"%R_EXE%" --vanilla -f "Attendance_washing.R" --args %pcl文件名% %excel文件名%


echo.
echo.
echo.

echo 考勤数据清洗完毕！
echo.
echo.
echo.

pause