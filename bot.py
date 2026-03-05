import telebot
import re
from docx import Document
from io import BytesIO
import os
import time

# ---- Health check сервер для Render ----
from threading import Thread
from http.server import HTTPServer, BaseHTTPRequestHandler

class HealthHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.end_headers()
        self.wfile.write(b'OK')
    
    def log_message(self, format, *args):
        # Отключаем логирование запросов
        pass

def run_health_server():
    try:
        server = HTTPServer(('0.0.0.0', 8000), HealthHandler)
        print("✅ Health check сервер запущен на порту 8000")
        server.serve_forever()
    except Exception as e:
        print(f"❌ Ошибка health check сервера: {e}")

# Запускаем health check в отдельном потоке
Thread(target=run_health_server, daemon=True).start()
# ----------------------------------------

# Токен твоего бота
TOKEN = "8776147375:AAFVVcp-xlw0mU6cfnT9nUN9za8WPIP9_9Y"

bot = telebot.TeleBot(TOKEN)

# Загружаем данные компании
def load_company_data():
    data = {}
    current_section = "general"
    
    try:
        with open("company_data.txt", "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                
                section_match = re.match(r"\[(.+)\]", line)
                if section_match:
                    current_section = section_match.group(1)
                    continue
                
                if "=" in line:
                    key, value = line.split("=", 1)
                    key = key.strip()
                    value = value.strip()
                    data[key] = value
        
        print("✅ Данные компании загружены")
        print(f"   Директор: {data.get('director', 'не указан')}")
        print(f"   Бухгалтер: {data.get('chief_accountant', 'не указан')}")
        print(f"   Сайт: {data.get('website', 'не указан')}")
        return data
    except Exception as e:
        print(f"❌ Ошибка загрузки данных: {e}")
        return {}

# Формируем банковские реквизиты (только значения)
def get_bank_details(data):
    lines = []
    if data.get('account'):
        lines.append(data['account'])
    if data.get('bank_name'):
        lines.append(data['bank_name'])
    if data.get('bank_address'):
        lines.append(data['bank_address'])
    if data.get('corr_account'):
        lines.append(data['corr_account'])
    if data.get('bik'):
        lines.append(data['bik'])
    return '\n'.join(lines)

# Формируем контактное лицо
def get_contact_person(data):
    contact = data.get('contact_person', '')
    if data.get('contact_phone'):
        contact = f"{contact}, {data.get('contact_phone')}"
    return contact

# Функция проверки таблицы
def is_legal_entity_table(table):
    # Собираем текст из первых нескольких ячеек таблицы
    sample_text = ""
    for i, row in enumerate(table.rows):
        if i < 5:  # смотрим первые 5 строк
            for cell in row.cells:
                sample_text += cell.text.lower() + " "
    
    # Если есть явное указание на ИП - это не наша таблица
    if "индивидуальный предприниматель" in sample_text or "ип" in sample_text:
        print(f"      → Это таблица для ИП, пропускаем")
        return False
    
    # Если есть признаки ЮЛ - это наша таблица
    legal_indicators = ["юридическ", "участник закупки", "инн организации", "кпп", "огрн"]
    for indicator in legal_indicators:
        if indicator in sample_text:
            print(f"      → Это таблица для ЮЛ, обрабатываем")
            return True
    
    # По умолчанию считаем, что первая таблица с данными - для ЮЛ
    if "№ п/п" in sample_text and "наименование" in sample_text:
        print(f"      → Похоже на форму заявки, обрабатываем")
        return True
    
    print(f"      → Не удалось определить тип, пропускаем")
    return False

# Заполняем документ
def fill_document(doc, data):
    replaced_count = 0
    bank_details = get_bank_details(data)
    contact_person = get_contact_person(data)
    
    print("🔍 Начинаем заполнение документа...")
    
    # Проходим по всем таблицам
    for table_idx, table in enumerate(doc.tables):
        print(f"   📋 Анализируем таблицу {table_idx + 1}")
        
        # Проверяем, нужно ли обрабатывать эту таблицу
        if not is_legal_entity_table(table):
            print(f"   ⏭️ Пропущена таблица {table_idx + 1}")
            continue
        
        print(f"   ✅ Обрабатываем таблицу {table_idx + 1} (для ЮЛ)")
        
        # Проходим по строкам таблицы
        for row in table.rows:
            if len(row.cells) < 3:
                continue
            
            # В таблице 3 колонки:
            # 0 - № п/п (пропускаем)
            # 1 - Предоставляемая информация (читаем отсюда)
            # 2 - Данные об Участнике закупки (пишем сюда)
            
            left_cell = row.cells[1]   # что нужно заполнить
            right_cell = row.cells[2]  # куда вставлять
            
            left_text = left_cell.text.strip()
            
            # Пропускаем заголовки и пустые строки
            if not left_text or left_text.lower() in ["№ п/п", "предоставляемая информация", "данные об участнике закупки"]:
                continue
            
            # Проверяем, пустая ли правая ячейка
            right_text = right_cell.text.strip()
            if right_text and right_text != left_text:
                continue
            
            left_lower = left_text.lower()
            value = None
            
            # Основные реквизиты
            if "наименование участника закупки" in left_lower:
                value = data.get('full_name')
                print(f"      🏢 Найдено наименование: {value}")
            elif "фирменное наименование" in left_lower:
                value = data.get('short_name')
                print(f"      🏢 Найдено фирменное: {value}")
            elif "адрес места нахождения" in left_lower:
                value = data.get('legal_address')
                print(f"      📍 Найден юр.адрес: {value}")
            elif "фактический адрес" in left_lower:
                value = data.get('fact_address')
                print(f"      📍 Найден факт.адрес: {value}")
            
            # ИНН (только для организации)
            elif "инн организации" in left_lower or "инн участника закупки" in left_lower:
                value = data.get('inn')
                print(f"      🔢 Найден ИНН: {value}")
            # Остальные ИНН пропускаем
            elif "инн учредителя" in left_lower or "инн учредителей" in left_lower:
                print(f"      ⏭️ Пропущен ИНН учредителя")
                continue
            elif "инн членов коллегиального" in left_lower:
                print(f"      ⏭️ Пропущен ИНН членов коллегиального органа")
                continue
            elif "инн лица, исполняющего функции" in left_lower:
                print(f"      ⏭️ Пропущен ИНН руководителя")
                continue
            
            # Коды статистики
            elif "кпп" in left_lower:
                value = data.get('kpp')
                print(f"      🔢 Найден КПП: {value}")
            elif "окпо" in left_lower:
                value = data.get('okpo')
                print(f"      🔢 Найден ОКПО: {value}")
            elif "октмо" in left_lower:
                value = data.get('oktmo')
                print(f"      🔢 Найден ОКТМО: {value}")
            elif "окопф" in left_lower:
                value = data.get('okopf')
                print(f"      🔢 Найден ОКОПФ: {value}")
            elif "оквэд" in left_lower or "коды оквэд" in left_lower:
                value = data.get('okved')
                print(f"      🔢 Найден ОКВЭД: {value}")
            elif "огрн" in left_lower:
                value = data.get('ogrn')
                print(f"      🔢 Найден ОГРН: {value}")
            
            # Контакты (телефон, email, сайт)
            elif ("телефон" in left_lower or "тел." in left_lower or "факс" in left_lower) and "руководител" not in left_lower and "бухгалтер" not in left_lower and "контактн" not in left_lower:
                value = data.get('phone')
                print(f"      📞 Найден телефон: {value}")
            elif "email" in left_lower or "электронной почты" in left_lower:
                value = data.get('email')
                print(f"      📧 Найден email: {value}")
            elif "сайт" in left_lower or "страницы в интернете" in left_lower or "internet" in left_lower or "interne" in left_lower:
                value = data.get('website')
                print(f"      🌐 Найден сайт: {value}")
            
            # РУКОВОДИТЕЛЬ - только по слову "руководител", игнорируем "телефон" в скобках
            elif "руководител" in left_lower:
                value = data.get('director')
                print(f"      👤 Найден руководитель (ФИО): {value}")
            
            # БУХГАЛТЕР - только по слову "бухгалтер", игнорируем "телефон" в скобках
            elif "бухгалтер" in left_lower:
                value = data.get('chief_accountant')
                print(f"      👤 Найден бухгалтер (ФИО): {value}")
            
            # Контактное лицо - с телефоном
            elif "контактн" in left_lower and "лиц" in left_lower:
                value = contact_person
                print(f"      📞 Найдено контактное лицо: {value}")
            
            # Дополнительная информация
            elif "регистрирующий орган" in left_lower:
                value = data.get('registration_authority')
                print(f"      📅 Найден регистрирующий орган: {value}")
            elif "дата регистрации" in left_lower or "дата, № свидетельства" in left_lower:
                value = data.get('ogrn')
                print(f"      📅 Найдена дата регистрации/ОГРН: {value}")
            
            # Банковские реквизиты
            elif "банковские реквизиты" in left_lower:
                if bank_details:
                    for paragraph in right_cell.paragraphs:
                        paragraph.clear()
                    
                    lines = bank_details.split('\n')
                    for i, line in enumerate(lines):
                        if line:
                            if i == 0 and right_cell.paragraphs:
                                right_cell.paragraphs[0].add_run(line)
                            else:
                                right_cell.add_paragraph(line)
                    replaced_count += 1
                    print(f"      ✅ Заполнены банковские реквизиты")
                    continue
            
            # Если нашли значение
            if value and value != left_text:
                # Очищаем правую ячейку
                for paragraph in right_cell.paragraphs:
                    paragraph.clear()
                # Вставляем значение
                right_cell.paragraphs[0].add_run(value)
                replaced_count += 1
                print(f"      ✅ Вставлено в правый столбец: '{value}'")
    
    print(f"📊 Всего замен: {replaced_count}")
    return replaced_count

@bot.message_handler(commands=['start'])
def send_welcome(message):
    bot.reply_to(message,
        "👋 Привет! Я бот для заполнения тендерных документов компании «Ювента».\n\n"
        "📎 Отправь мне файл .docx с формой, и я заполню пустые ячейки в правом столбце таблицы для ЮЛ.\n\n"
        "Команды:\n"
        "/start - приветствие\n"
        "/help - помощь\n"
        "/data - мои данные")

@bot.message_handler(commands=['help'])
def send_help(message):
    bot.reply_to(message,
        "🤖 Как работать:\n\n"
        "1. Отправь файл .docx с таблицей\n"
        "2. Я найду таблицу для ЮЛ\n"
        "3. Прочитаю, какие данные нужны, из левого столбца\n"
        "4. Вставлю их в правый столбец\n"
        "5. Получи готовый документ\n\n"
        "📌 Важно:\n"
        "• Заполняю ТОЛЬКО правый столбец\n"
        "• Не трогаю левый столбец\n"
        "• Пропускаю ИНН учредителей и членов органов\n"
        "• Банковские реквизиты вставляю одной ячейкой")

@bot.message_handler(commands=['data'])
def show_data(message):
    data = load_company_data()
    if not data:
        bot.reply_to(message, "❌ Данные не загружены")
        return
    
    response = "📋 **Мои данные:**\n\n"
    response += f"🏢 {data.get('full_name', '')}\n"
    response += f"📌 {data.get('short_name', '')}\n\n"
    response += f"📍 Юр.адрес: {data.get('legal_address', '')}\n"
    response += f"📍 Факт.адрес: {data.get('fact_address', '')}\n\n"
    response += f"🔢 ИНН: {data.get('inn', '')}\n"
    response += f"🔢 КПП: {data.get('kpp', '')}\n"
    response += f"🔢 ОГРН: {data.get('ogrn', '')}\n\n"
    response += f"👤 Директор: {data.get('director', '')}\n"
    response += f"👤 Бухгалтер: {data.get('chief_accountant', '')}\n"
    response += f"📞 Контакт: {data.get('contact_person', '')} {data.get('contact_phone', '')}\n"
    response += f"🌐 Сайт: {data.get('website', '')}"
    
    bot.reply_to(message, response)

@bot.message_handler(content_types=['document'])
def handle_document(message):
    try:
        if not message.document.file_name.endswith('.docx'):
            bot.reply_to(message, "❌ Отправь файл .docx")
            return
        
        data = load_company_data()
        if not data:
            bot.reply_to(message, "❌ Ошибка загрузки данных")
            return
        
        bot.reply_to(message, "⏳ Обрабатываю документ...")
        
        file_info = bot.get_file(message.document.file_id)
        downloaded_file = bot.download_file(file_info.file_path)
        
        doc = Document(BytesIO(downloaded_file))
        replaced = fill_document(doc, data)
        
        output = BytesIO()
        doc.save(output)
        output.seek(0)
        
        bot.send_document(
            message.chat.id,
            output,
            visible_file_name=f"FILLED_{message.document.file_name}",
            caption=f"✅ Готово! Замен: {replaced}"
        )
        
    except Exception as e:
        bot.reply_to(message, f"❌ Ошибка: {str(e)}")

print("🤖 Бот запущен!")
print(f"📁 Папка: {os.getcwd()}")
print("=" * 40)

if __name__ == "__main__":
    while True:
        try:
            bot.polling(none_stop=True)
        except Exception as e:
            print(f"❌ Ошибка: {e}")
            time.sleep(5)
