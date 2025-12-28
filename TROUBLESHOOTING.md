# 🔧 Решение проблемы остановки бота

## Проблема
Бот останавливается на сервере через некоторое время работы.

## Причины
1. **Сетевые ошибки** - потеря соединения с Telegram API
2. **Таймауты** - превышение времени ожидания запросов
3. **Необработанные исключения** - ошибки в коде без перехвата
4. **Ограничения хостинга** - лимиты по памяти, CPU или времени работы

## ✅ Реализованные исправления

### 1. Улучшенный infinity_polling
Добавлены параметры для стабильной работы:
```python
bot.infinity_polling(
    timeout=60,              # Таймаут запроса
    long_polling_timeout=60, # Long polling таймаут
    skip_pending=True,       # Пропускать старые сообщения
    logger_level=10,         # Уровень логирования
    allowed_updates=None,    # Все типы обновлений
    restart_on_change=False  # Не перезапускать при изменениях
)
```

### 2. Обработка ошибок в фоновых потоках
- `reminders_loop()` - улучшена обработка ошибок
- `auto_clean_loop()` - добавлена защита от падений

### 3. Уведомления админов при падении
При критических ошибках администраторы получают уведомление в Telegram.

### 4. Скрипты автоматического перезапуска

#### Для Windows (PowerShell):
```powershell
.\keep_alive.ps1
```

#### Для Linux/macOS (Bash):
```bash
chmod +x keep_alive.sh
./keep_alive.sh
```

## 🚀 Как запустить

### Вариант 1: Обычный запуск
```bash
python bot.py
```

### Вариант 2: С автоматическим перезапуском (Windows)
```powershell
.\keep_alive.ps1
```

### Вариант 3: С автоматическим перезапуском (Linux/macOS)
```bash
./keep_alive.sh
```

### Вариант 4: Как системный сервис (Linux)

Создайте файл `/etc/systemd/system/telegram-bot.service`:
```ini
[Unit]
Description=Telegram Bot Service
After=network.target

[Service]
Type=simple
User=your_username
WorkingDirectory=/path/to/Share_bot
ExecStart=/usr/bin/python3 /path/to/Share_bot/bot.py
Restart=always
RestartSec=10

[Install]
WantedBy=multi-user.target
```

Запустите сервис:
```bash
sudo systemctl daemon-reload
sudo systemctl enable telegram-bot
sudo systemctl start telegram-bot
sudo systemctl status telegram-bot
```

## 📊 Мониторинг

### Проверка статуса (если запущен как сервис):
```bash
sudo systemctl status telegram-bot
```

### Просмотр логов:
```bash
sudo journalctl -u telegram-bot -f
```

### Перезапуск вручную:
```bash
sudo systemctl restart telegram-bot
```

## 🐛 Диагностика проблем

### 1. Бот не запускается
- Проверьте TOKEN в переменных окружения или в коде
- Убедитесь, что установлены зависимости: `pip install -r requirements.txt`
- Проверьте права доступа к файлам данных

### 2. Бот часто перезапускается
- Проверьте логи на наличие ошибок
- Убедитесь, что хватает памяти (минимум 256MB)
- Проверьте доступ к интернету и Telegram API

### 3. Бот не отвечает на команды
- Проверьте, что бот запущен: `ps aux | grep bot.py`
- Проверьте сетевое соединение
- Убедитесь, что TOKEN корректный

## ⚙️ Рекомендации для продакшена

1. **Используйте переменные окружения для TOKEN:**
   ```bash
   export BOT_TOKEN="your_token_here"
   ```

2. **Настройте логирование:**
   - Логи помогут найти причину падений
   - Используйте `journalctl` для systemd сервисов

3. **Мониторинг:**
   - Настройте алерты при падении бота
   - Используйте uptimerobot.com или подобные сервисы

4. **Резервное копирование:**
   - Регулярно делайте бэкап `data.json`
   - Храните копии на внешнем хранилище

5. **Обновления:**
   - Регулярно обновляйте `pyTelegramBotAPI`
   - Следите за изменениями в Telegram Bot API

## 📝 Примечания

- Бот автоматически переподключается при сетевых ошибках
- Скрипт `keep_alive` перезапустит бота в случае критической ошибки
- Максимум 10 перезапусков за 5 минут (защита от loop)
- Health server работает на порту из переменной `PORT` (по умолчанию 8080)

## 🔗 Полезные ссылки

- [pyTelegramBotAPI документация](https://github.com/eternnoir/pyTelegramBotAPI)
- [Telegram Bot API](https://core.telegram.org/bots/api)
- [Systemd сервисы](https://www.freedesktop.org/software/systemd/man/systemd.service.html)
