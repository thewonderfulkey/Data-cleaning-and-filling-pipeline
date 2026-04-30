::[Bat To Exe Converter]
::
::YAwzoRdxOk+EWAjk
::fBw5plQjdCuDJGmW+0g1Kw9HcCGaOWeFIrQI6cvz7uSAp3EUV+0xRL1dL2QIzS6WLqFjhXBj33lV+A==
::YAwzuBVtJxjWCl3EqQJgSA==
::ZR4luwNxJguZRRnk
::Yhs/ulQjdF+5
::cxAkpRVqdFKZSDk=
::cBs/ulQjdF+5
::ZR41oxFsdFKZSDk=
::eBoioBt6dFKZSDk=
::cRo6pxp7LAbNWATEpCI=
::egkzugNsPRvcWATEpCI=
::dAsiuh18IRvcCxnZtBJQ
::cRYluBh/LU+EWAnk
::YxY4rhs+aU+JeA==
::cxY6rQJ7JhzQF1fEqQJQ
::ZQ05rAF9IBncCkqN+0xwdVs0
::ZQ05rAF9IAHYFVzEqQJQ
::eg0/rx1wNQPfEVWB+kM9LVsJDGQ=
::fBEirQZwNQPfEVWB+kM9LVsJDGQ=
::cRolqwZ3JBvQF1fEqQJQ
::dhA7uBVwLU+EWDk=
::YQ03rBFzNR3SWATElA==
::dhAmsQZ3MwfNWATElA==
::ZQ0/vhVqMQ3MEVWAtB9wSA==
::Zg8zqx1/OA3MEVWAtB9wSA==
::dhA7pRFwIByZRRnk
::Zh4grVQjdCuDJGmW+0g1Kw9HcCGaOWeFIrQI6cvz7uSAp3GboTK5lUFeHlAJ0AacNq3W+krE6vyvSE3hwp6cmpVbiEExsWsi
::YB416Ek+ZG8=
::
::
::978f952a14a936cc963da21a135fa983
@echo off
setlocal


set R_EXE=D:\Projects\Exel_DataChange\数据处理（R）\R-Portable\App\R-Portable\bin\R.exe


set /p pcl文件名=请输入pcl文件名（例如：pcl_2024-12-09-2024-12-15）
set /p excel文件名=请输入需要填写的excel文件名（例如：班级看板）
set /p 最小日期=请输入词测时间的最小日期（例如：2024-12-9）
set /p 最大日期=请输入词测时间的最大日期（例如：2024-12-15）


"%R_EXE%" --vanilla -f "Attendance_washing.R" --args %pcl文件名% %excel文件名%
"%R_EXE%" --vanilla -f "Vocabulary_washing.R" --args %excel文件名% %最小日期% %最大日期%

echo.
echo.
echo.

echo 考勤和词测数据清洗完毕！
echo.
echo.
echo.

pause