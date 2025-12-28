#!/bin/bash
# Скрипт для автоматического запуска и перезапуска бота на Linux/macOS
# Использование: chmod +x keep_alive.sh && ./keep_alive.sh

BOT_SCRIPT="bot.py"
PYTHON_CMD="python3"
MAX_RESTARTS=10
RESTART_DELAY=5
RESTART_WINDOW=300

echo "=================================================="
echo "🔄 Сторож бота запущен"
echo "   Скрипт: $BOT_SCRIPT"
echo "   Максимум перезапусков: $MAX_RESTARTS за ${RESTART_WINDOW}с"
echo "=================================================="
echo ""

declare -a RESTART_TIMES

while true; do
    START_TIME=$(date +%s)
    echo "[$(date '+%H:%M:%S')] 🚀 Запуск бота..."
    
    # Запускаем бот и ждём завершения
    $PYTHON_CMD $BOT_SCRIPT
    EXIT_CODE=$?
    
    END_TIME=$(date +%s)
    RUN_TIME=$((END_TIME - START_TIME))
    
    # Удаляем старые записи о перезапусках
    NEW_TIMES=()
    for t in "${RESTART_TIMES[@]}"; do
        if [ $((END_TIME - t)) -lt $RESTART_WINDOW ]; then
            NEW_TIMES+=($t)
        fi
    done
    RESTART_TIMES=("${NEW_TIMES[@]}")
    
    # Добавляем текущий перезапуск
    RESTART_TIMES+=($END_TIME)
    
    echo ""
    echo "[$(date '+%H:%M:%S')] ⛔ Бот остановлен"
    echo "   Код выхода: $EXIT_CODE"
    echo "   Время работы: ${RUN_TIME}с"
    echo "   Перезапусков за последние ${RESTART_WINDOW}с: ${#RESTART_TIMES[@]}"
    
    # Проверяем количество перезапусков
    if [ ${#RESTART_TIMES[@]} -ge $MAX_RESTARTS ]; then
        echo ""
        echo "❌ КРИТИЧЕСКАЯ ОШИБКА!"
        echo "   Слишком много перезапусков (${#RESTART_TIMES[@]}) за короткое время."
        echo "   Остановка сторожа. Проверьте логи и исправьте ошибки."
        echo ""
        exit 1
    fi
    
    # Ждём перед перезапуском
    echo "[$(date '+%H:%M:%S')] ⏳ Перезапуск через ${RESTART_DELAY}с..."
    sleep $RESTART_DELAY
    echo ""
done
