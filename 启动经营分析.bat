@echo off
chcp 936 >nul
title 经营分析 Agent
cd /d "%~dp0"
set "PY="
where python >nul 2>nul
if not errorlevel 1 set "PY=python"
if not defined PY (
  where py >nul 2>nul
  if not errorlevel 1 set "PY=py -3"
)
if not defined PY (
  echo.
  echo [错误] 没有找到 Python。
  echo 请先安装 Python 3.9 及以上版本（安装时勾选 "Add python.exe to PATH"），再双击本文件。
  echo 安装包：https://www.python.org/downloads/
  echo.
  pause
  exit /b 1
)
echo.
echo 正在启动 经营分析 Agent ...（浏览器会自动打开 http://127.0.0.1:8767/ ）
echo 保持本窗口打开即可使用；关闭本窗口 = 停止服务。
echo.
%PY% app.py
if errorlevel 1 (
  echo.
  echo 服务异常退出，请把上面的报错信息截图发给卖家。
  pause
)