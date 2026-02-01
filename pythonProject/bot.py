import pandas as pd
import os
import tempfile
from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes

# Путь к твоему Excel-файлу
EXCEL_PATH = 'data.xlsx'

# Загружаем данные при запуске (один раз!)
print("⏳ Загружаю Excel-файл... Это может занять 10–30 секунд...")
df = pd.read_excel(EXCEL_PATH, sheet_name=0)

# Приводим названия столбцов к нижнему регистру и убираем пробелы по краям
df.columns = [col.strip().lower() for col in df.columns]

# 🔍 Печатаем список столбцов — чтобы ты видела, что всё правильно
print("✅ Столбцы в файле:", list(df.columns))

# ⚙️ Указываем, по каким столбцам искать товары
search_columns = [
    'номер материала',
    'краткое наименование',
    'полное наименование',
    'наименование 2-го уровня',
    'наименование 3-го уровня'
]

# Создаём объединённое текстовое поле для быстрого поиска
df['search_text'] = df[search_columns].apply(
    lambda row: ' '.join(row.dropna().astype(str)),
    axis=1
)

print(f"✅ Загружено {len(df)} строк. Бот готов к работе!")


# Функция поиска с нормализацией запятой/точки
def search_items(query):
    query = query.strip().lower()
    if len(query) < 2:
        return []

    # Разбиваем запрос на слова
    keywords = [word.strip() for word in query.split() if word.strip()]
    if not keywords:
        return []

    # Первое слово — обязательное (тип товара)
    mandatory_word = keywords[0]
    optional_words = keywords[1:]  # Остальные — уточнения

    # Нормализация: заменяем ',' на '.' для корректного сравнения чисел
    def normalize_text(text):
        if isinstance(text, str):
            return text.replace(',', '.').lower()
        return str(text).replace(',', '.').lower()

    # Создаём нормализованное поле, если ещё не создано
    if 'search_text_norm' not in df.columns:
        df['search_text_norm'] = df['search_text'].apply(normalize_text)

    # Нормализуем ключевые слова
    mandatory_norm = mandatory_word.replace(',', '.')
    mask = df['search_text_norm'].str.contains(mandatory_norm, case=False, na=False)

    for word in optional_words:
        word_norm = word.replace(',', '.')
        mask = mask & df['search_text_norm'].str.contains(word_norm, case=False, na=False)

    results = df[mask].to_dict('records')
    return results


# Обработчик команды /start
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Привет! Я бот для поиска товаров по спецификации.\n"
        "Можно искать по названию: Сверло SAMG, Винт М8 12.9\n"
        "Или по номеру материала: 1000039, ABC-123\n"
        "💡 Совет: первое слово — тип товара или номер, остальное — уточнения."
    )

# Обработчик текстовых сообщений — показывает результат + отправляет CSV
async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_query = update.message.text.strip()

    if len(user_query) < 2:
        await update.message.reply_text("Пожалуйста, введи запрос длиной от 2 символов.")
        return

    results = search_items(user_query)

    if not results:
        await update.message.reply_text(f"❌ Ничего не найдено по запросу: `{user_query}`")
        return

    # === Часть 1: Показываем краткий результат в чате (первые 5 товаров) ===
    response = f"✅ Найдено {len(results)} товаров по запросу `{user_query}`:\n\n"
    for i, item in enumerate(results[:5], 1):  # Показываем первые 5
        name = item.get('краткое наименование', '—')
        full_name = item.get('полное наименование', '—')
        unit = item.get('еи', '—')
        level2 = item.get('наименование 2-го уровня', '—')
        level3 = item.get('наименование 3-го уровня', '—')

        material_number = item.get('номер материала', '—')
        response += (
            f"{i}. 📦 {material_number}\n"
            f"   ➤ Название: {name}\n"
            f"   ➤ Полное: {full_name}\n"
            f"   ➤ Ед. изм.: {unit}\n"
            f"   ➤ Уровень 2: {level2}\n"
            f"   ➤ Уровень 3: {level3}\n"
            f"   ———————\n"
        )

    if len(results) > 5:
        response += f"\n📎 *Все {len(results)} результатов прикреплены в CSV-файле ниже.*"

    await update.message.reply_text(response, parse_mode='Markdown')

    # === Часть 2: Готовим и отправляем CSV-файл (в кодировке Windows) ===
    results_df = pd.DataFrame(results)

    columns_to_show = [
        'номер материала',
        'краткое наименование',
        'полное наименование',
        'еи',
        'наименование 2-го уровня',
        'наименование 3-го уровня'
    ]
    available_columns = [col for col in columns_to_show if col in results_df.columns]
    results_df = results_df[available_columns]

    # Сохраняем в cp1251 — для корректного открытия двойным кликом в Excel
    with tempfile.NamedTemporaryFile(mode='w', suffix='.csv', delete=False, encoding='cp1251') as tmp_file:
        results_df.to_csv(tmp_file.name, index=False, sep=';', encoding='cp1251')
        tmp_file_path = tmp_file.name

    # Отправляем файл
    try:
        await update.message.reply_document(
            document=open(tmp_file_path, 'rb'),
            filename=f"результат_поиска_{len(results)}_товаров.csv",
            caption="📄 Файл содержит все найденные товары. Откройте двойным кликом в Excel."
        )
    finally:
        os.unlink(tmp_file_path)


# Основная функция запуска
def main():
    # ⚠️ ЗАМЕНИ ЭТОТ ТОКЕН НА СВОЙ!
    BOT_TOKEN = "8476024103:AAFO48RM0FXKmeXi8_C5wtqlIhWpG7HAHSA"

    application = Application.builder().token(BOT_TOKEN).build()

    application.add_handler(CommandHandler("start", start))
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))

    print("🚀 Бот запущен. Жду сообщений в Telegram...")
    application.run_polling()


if __name__ == '__main__':
    main()