@echo off
set d=%date:~10,4%%date:~4,2%%date:~7,2%
set t=%time:~0,2%%time:~3,2%
set t=%t: =0%
if not exist backups mkdir backups
copy ticket.db backups\ticket_%d%_%t%.db
echo Backup created: backups\ticket_%d%_%t%.db
pause
