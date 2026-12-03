@echo off
chcp 65001 >nul
setlocal
REM ============================================
REM  泰和泰文书检查 Skill 一键安装（Windows）
REM  安装到：DeepSeek(DSH) / Claude Code 的技能目录
REM ============================================
set "SRC=%~dp0skill"
if not exist "%SRC%\SKILL.md" (
    echo [错误] 找不到 skill 目录，请保持解压后的文件夹结构完整后重试。
    pause & exit /b 1
)

REM ---- 1) DeepSeek（DSH）----
set "DST=%USERPROFILE%\.dsh\skills\tahota-doc-format-check"
xcopy /E /I /Y "%SRC%\." "%DST%" >nul
echo [1/3] 已安装到 %DST%

REM ---- 2) Claude Code ----
set "CLAUDE=%USERPROFILE%\.claude\skills\tahota-doc-format-check"
xcopy /E /I /Y "%SRC%\." "%CLAUDE%" >nul
echo [2/3] 已安装到 %CLAUDE%

REM ---- 3) Python 依赖（可选；DeepSeek 用户自带可跳过）----
where python >nul 2>nul
if %errorlevel%==0 (
    python -m pip install --quiet python-docx 2>nul
    if %errorlevel%==0 (
        echo [3/3] python-docx 已就绪（MCP 方式可用）
    ) else (
        echo [3/3] python 存在但 pip 安装失败，MCP 方式暂不可用（不影响 DSH / 提示词版）
    )
) else (
    echo [3/3] 未检测到 python，跳过（DSH 用户自带运行环境，可忽略）
)

echo.
echo 安装完成。打开（或重启）你的 AI 客户端，把 .docx 文书拖进去说：
echo     用泰和泰文书检查 skill 检查这份文书
echo.
pause
