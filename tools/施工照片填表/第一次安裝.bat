@echo off
chcp 65001 >nul
echo === 施工照片填表：第一次安裝 ===
where py >nul 2>nul
if errorlevel 1 (
  echo 安裝 Python 中（需要網路，可能要按一次允許）...
  winget install -e --id Python.Python.3.12 --scope user --accept-package-agreements --accept-source-agreements
  where py >nul 2>nul
  if errorlevel 1 (
    echo.
    echo Python 裝好了，請把這個視窗關掉，再按兩下 第一次安裝.bat 一次。
    echo 如果一直失敗，請到 https://www.python.org/downloads/ 下載安裝，安裝時勾選 Add python.exe to PATH。
    pause
    exit /b
  )
)
echo 安裝辨識套件中...
py -m pip install --user --upgrade rapidocr_onnxruntime pillow pillow-heif
if errorlevel 1 (
  echo 套件安裝失敗，請把畫面拍照傳給管理的人。
) else (
  echo.
  echo 安裝完成！之後只要按兩下 施工照片填表 資料夾裡的 產生Word.bat。
)
pause
