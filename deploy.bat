@echo off
echo.
echo ========================================
echo   Асем ай — Публикация на сайт
echo ========================================
echo.

cd /d "C:\Users\Asus\Desktop\curort saryagash"

echo [1/3] Добавляем файлы...
git add .

echo [2/3] Создаём коммит...
git commit -m "update %date% %time%"

echo [3/3] Отправляем на GitHub...
git push

echo.
echo ========================================
echo   Готово! Сайт обновится через 1-2 мин
echo   https://bagration-lab.github.io/asem-ai/
echo ========================================
echo.
pause
