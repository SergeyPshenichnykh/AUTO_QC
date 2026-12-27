# AUTO_QC

Повна робоча копія програми з `F:\AUTO_QC`: код зі справжніми налаштуваннями (`01_Program`) і файли для дейліка та карт (`tool`).

## Як відновити

1. Скопіюйте папки `01_Program` і `tool` у `F:\AUTO_QC`. Код правити не треба.
2. У `01_Program\config.json` впишіть пароль FTP у поле `pass` і ключі погоди `ecowitt_application_key` та `ecowitt_api_key`. Лише ці три поля тут порожні.
3. Запустіть `01_Program\start.bat`. Потрібен Python 3.9 або новіший, для карт ще Pillow.
