# Подключение Google Sheets

По умолчанию данные берутся из Excel. Для Google Sheets нужен **API ключ**.

## 1. Откройте доступ к таблице

**Файл → Доступ** → **Все, у кого есть ссылка, могут просматривать**.

## 2. Создайте API ключ Google

1. [Google Cloud Console](https://console.cloud.google.com/) → **Создать проект** (или выберите существующий)
2. **APIs & Services** → **Library** → найдите **Google Sheets API** → **Enable**
3. **APIs & Services** → **Credentials** → **Create credentials** → **API key**
4. (Рекомендуется) Ограничьте ключ: **Application restrictions** → **HTTP referrers** или **IP addresses**

## 3. Запуск

```bash
export GOOGLE_SHEETS_ID=1uJ8UO-ayt-magbjpnrCEI_DDTdoW68zR
export GOOGLE_SHEETS_API_KEY=ваш_api_ключ
./run.sh
```

Или в одной строке:

```bash
GOOGLE_SHEETS_ID=1uJ8UO-ayt-magbjpnrCEI_DDTdoW68zR GOOGLE_SHEETS_API_KEY=AIza... ./run.sh
```

## Имена листов

Ожидаются: **Пайка**, **Сборка**, **Поступление на склад**, **Логистика в РФ**, **Оплаты**, **Производство в Китае**, **Закупка в РФ**.

Если в таблице есть лист **MASTER_Overview** с колонками (Проект, Месяц, Пайка план, Пайка факт, …), он тоже будет использоваться.
