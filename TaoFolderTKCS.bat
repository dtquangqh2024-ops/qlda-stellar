@echo off
rem Tao folder TKCS cho cac du an. Dat file nay trong THU MUC GOC roi bam dup.
rem Folder da co thi giu nguyen, khong ghi de.
cd /d "%~dp0"
call :tao "LHS-01 NOXH Bau Va"
call :tao "LHS-02 NOXH Huong So"
call :tao "LHS-03 NOTM Nha Trang"
call :tao "LHS-04 NOXH Minh Tan"
call :tao "LHS-05 NOXH Ngoc Hoi"
call :tao "LHS-06 NOXH Quang Tri"
call :tao "RMH-01 KNO Minh Tan"
call :tao "RMH-02 KNO Sam Son"
call :tao "RMH-03 KNO Ngoc Xuyen"
call :tao "RMH-04 KNO Pho Noi"
call :tao "RMH-05 KNO Lang Giang"
call :tao "UNI-01 IA25 Astor 1"
call :tao "UNI-02 232 Minh Khai BLD"
call :tao "UNI-03 Nguyen Hoang BLD"
call :tao "UNI-04 Duc Giang RSD"
call :tao "UNI-05 Van Hoi CPL"
call :tao "UNI-06 Lai Yen RSD"
call :tao "UNI-07 D13 CPL"
call :tao "UNI-08 Dinh Cong CPL"
call :tao "UNI-09 Co Nhue"
call :tao "UNI-10 79 Lac Trung"
call :tao "UNI-11 605 Minh Khai"
call :tao "UNI-12 CHU VAN AN"
call :tao "UNI-13 Ha Dong"
call :tao "UNI-14 Phu Gia"
echo.
set /p MOI=Them du an moi? Go "MA Ten khong dau" (vi du UNI-15 Ten du an), bo trong de thoat: 
if not "%MOI%"=="" call :tao "%MOI%"
echo Xong. Cho Google Drive dong bo xong roi bam "Link folders" trong app.
pause
goto :eof
:tao
if exist "%~1\TKCS\TAHK" if not exist "%~1\TKCS\HVAC" ren "%~1\TKCS\TAHK" "HVAC"
for %%F in ("Kien truc" "Ket cau" "MEP" "HVAC" "PCCC" "HTKT" "XLNT") do if not exist "%~1\TKCS\%%~F" mkdir "%~1\TKCS\%%~F"
echo  - %~1
goto :eof
