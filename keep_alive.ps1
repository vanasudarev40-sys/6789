# Скрипт для автоматического запуска и перезапуска бота
# Использование: .\keep_alive.ps1

$botScript = "bot.py"
$pythonCommand = "python"
$maxRestarts = 10 # Максимум перезапусков подряд
$restartDelay = 5 # Задержка между перезапусками (секунды)
$restartWindow = 300 # Окно времени для подсчёта перезапусков (секунды)

Write-Host "=" -NoNewline -ForegroundColor Cyan
Write-Host "=" * 49 -ForegroundColor Cyan
Write-Host "🔄 Сторож бота запущен" -ForegroundColor Green
Write-Host "   Скрипт: $botScript" -ForegroundColor Gray
Write-Host "   Максимум перезапусков: $maxRestarts за ${restartWindow}с" -ForegroundColor Gray
Write-Host "=" -NoNewline -ForegroundColor Cyan
Write-Host "=" * 49 -ForegroundColor Cyan
Write-Host ""

$restartTimes = @()

while ($true) {
    $startTime = Get-Date
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] " -NoNewline -ForegroundColor Yellow
    Write-Host "🚀 Запуск бота..." -ForegroundColor Green
    
    # Запускаем бот и ждём завершения
    & $pythonCommand $botScript
    
    $exitCode = $LASTEXITCODE
    $endTime = Get-Date
    $runTime = ($endTime - $startTime).TotalSeconds
    
    # Удаляем старые записи о перезапусках (старше restartWindow)
    $restartTimes = $restartTimes | Where-Object { ($endTime - $_).TotalSeconds -lt $restartWindow }
    
    # Добавляем текущий перезапуск
    $restartTimes += $endTime
    
    Write-Host ""
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] " -NoNewline -ForegroundColor Yellow
    Write-Host "⛔ Бот остановлен" -ForegroundColor Red
    Write-Host "   Код выхода: $exitCode" -ForegroundColor Gray
    Write-Host "   Время работы: $([math]::Round($runTime, 1))с" -ForegroundColor Gray
    Write-Host "   Перезапусков за последние ${restartWindow}с: $($restartTimes.Count)" -ForegroundColor Gray
    
    # Проверяем, не слишком ли много перезапусков
    if ($restartTimes.Count -ge $maxRestarts) {
        Write-Host ""
        Write-Host "❌ КРИТИЧЕСКАЯ ОШИБКА!" -ForegroundColor Red -BackgroundColor Black
        Write-Host "   Слишком много перезапусков ($($restartTimes.Count)) за короткое время." -ForegroundColor Red
        Write-Host "   Возможно, проблема с кодом или конфигурацией." -ForegroundColor Red
        Write-Host "   Остановка сторожа. Проверьте логи и исправьте ошибки." -ForegroundColor Red
        Write-Host ""
        exit 1
    }
    
    # Ждём перед перезапуском
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] " -NoNewline -ForegroundColor Yellow
    Write-Host "⏳ Перезапуск через ${restartDelay}с..." -ForegroundColor Cyan
    Start-Sleep -Seconds $restartDelay
    Write-Host ""
}
