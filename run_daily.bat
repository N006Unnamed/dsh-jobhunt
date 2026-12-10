@echo off
chcp 65001 >nul
cd /d "D:\deepseek harness workspace\dsh-jobhunt"
"C:\Users\lenovo\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe" runner.py %*
