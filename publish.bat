@echo off
cd /d D:\Closet || goto fail
findstr /x /c:"~$*" .gitignore >nul 2>&1 || (echo.>>.gitignore& echo ~$*>>.gitignore)
git add -A || goto fail
git diff --cached --quiet || git commit -m "Update closet" || goto fail
git pull --rebase || goto fail
git push || goto fail
echo.
echo Published. The website updates in a few minutes.
pause
exit /b
:fail
echo.
echo Something went wrong. Copy the message above and send it to Claude.
pause
