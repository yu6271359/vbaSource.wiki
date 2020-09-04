@echo off
set ns=0
rem startTime
set time1=%time%
echo now is %time1%
call :time2sec %time1%
set t1=%ns%
rem overTime
set /p timehh=please input the endtime(1~24):
set mmss=:00:00.00
echo overtime is %timehh%%mmss%
set /a t2=%timehh%*3600
set /a tdiff=%t2% - %t1%
shutdown.exe -s -t %tdiff%
echo It will be shutdown at %timehh% oclock

pause
goto :eof

:time2sec
rem to second
set tt=%1
set hh=%tt:~0,2%
set mm=%tt:~3,2%
set ss=%tt:~6,2%
set /a ns=(%hh%*60+%mm%)*60+%ss%
goto :eof