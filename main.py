import logging
import os
import random
import re
from logging.handlers import RotatingFileHandler

import pandas as pd
import requests
import vk_api
from dotenv import load_dotenv
from vk_api.keyboard import VkKeyboard, VkKeyboardColor
from vk_api.longpoll import VkLongPoll, VkEventType

# Максимальное допустимое значение для random_id в VK API
MAX_RANDOM_ID = 2**63 - 1

# Файл "Список адресов ПВЗ":
# Полное название актуального файла в корне проекта
PVZ_REFERENCE_FILE = 'Список адресов ПВЗ от 16.xlsx'
# Имя нужного "листа" (Указаны на нижней панели Excel)
PVZ_SHEET_NAME = 'Отчет слоя ПВЗ'
# Названия столбцов
PVZ_CODE_COLUMN = 'Наименование склада'   # Номера ПВЗ
PVZ_ADDRESS_COLUMN = 'Наименование СД'   # Адреса ПВЗ

# Файл "Список курьерских отгрузок"
# Названия столбцов
COURIER_FIO_COLUMN = 'ФИО Курьера'   # ФИО Курьеров
MAIN_PVZ_CODE_COLUMN = 'Получатели'   # Номера ПВЗ
NEW_ADDRESS_COLUMN = 'Адрес ПВЗ'   # (Новая) Адреса ПВЗ

# Словарь file_path текущих файлов по user_id
user_data = {}
# Словарь ФИО пользователей по user_id
user_fio = {}
# Множество пользователей, от которых ожидаем новое ФИО
waiting_fio = set()

# Словарь адресов ПВЗ, заполняется в main()
PVZ_MAPPING = None

# Клавиатура VK
main_keyboard = VkKeyboard(one_time=False)
main_keyboard.add_button('Изменить ФИО', color=VkKeyboardColor.SECONDARY)

# Логирование
LOG_DIR = 'logs'
LOG_FILE = os.path.join(LOG_DIR, 'bot.log')


def setup_logging():
    """
    Настраивает вывод логов в консоль и файл.
    """
    if logging.getLogger().handlers:
        return

    os.makedirs(LOG_DIR, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s | %(levelname)-8s | %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
        handlers=[
            logging.StreamHandler(),
            RotatingFileHandler(LOG_FILE,
                                maxBytes=1_000_000,
                                backupCount=5,
                                encoding='utf-8'),
        ],
    )

logger = logging.getLogger(__name__)


def get_random_id():
    """
    Генерирует значение random_id для сообщений.
    """
    return random.randint(1, MAX_RANDOM_ID)


def load_pvz_mapping():
    """
    Загружает список адресов ПВЗ и возвращает словарь {Номер_ПВЗ: Адрес}.
    Если файл не найден или не удалось прочитать, возвращает None.
    """
    if not os.path.exists(PVZ_REFERENCE_FILE):
        logger.error('Файл не найден: %s', PVZ_REFERENCE_FILE)
        return None
    try:
        df_ref = pd.read_excel(PVZ_REFERENCE_FILE, sheet_name=PVZ_SHEET_NAME)
        df_ref = df_ref[[PVZ_CODE_COLUMN, PVZ_ADDRESS_COLUMN]].dropna()
        mapping = dict(zip(df_ref[PVZ_CODE_COLUMN],
                           df_ref[PVZ_ADDRESS_COLUMN]))
        return mapping
    except Exception:
        logger.exception('Не удалось загрузить список адресов ПВЗ')
        return None


def cells_sort_key(value):
    """
    Преобразует номер ячейки "МК-21-08" в ключ сортировки (21, 8).
    """
    numbers = [int(n) for n in re.findall(r'\d+', str(value))]
    if not numbers:
        return (float('inf'),)
    return tuple(numbers)


def send_message(vk, user_id, message, keyboard=None):
    """
    Отправляет сообщение с клавиатурой (кнопкой) "Изменить ФИО".
    """
    vk.messages.send(
        user_id=user_id,
        message=message,
        random_id=get_random_id(),
        keyboard=(keyboard or main_keyboard).get_keyboard(),
    )


def handle_attachments(event, vk):
    user_id = event.user_id

    # Проверяем тип вложения
    attachment_type = event.attachments.get('attach1_type')
    if attachment_type != 'doc':
        send_message(vk, user_id,
                     'Пожалуйста, отправьте Excel‑файл со списком отгрузок')
        return

    # Получаем данные о файле
    try:
        message = vk.messages.getById(message_ids=event.message_id)
        file = message['items'][0]['attachments'][0]['doc']
        file_url = file['url']
        filename = file['title']
        file_extension = file['ext']
    except Exception:
        logger.exception('Не удалось получить данные о файле (user_id=%s)',
                         user_id)
        send_message(vk, user_id, 'Не удалось получить данные о файле')
        return

    # Проверяем расширение файла
    if file_extension != 'xlsx':
        send_message(vk, user_id, 'Пожалуйста, отправьте файл формата .xlsx')
        return

    # Скачиваем файл
    try:
        response = requests.get(file_url, timeout=30)
        response.raise_for_status()
    except Exception:
        logger.exception('Не удалось скачать файл (user_id=%s)', user_id)
        send_message(vk, user_id, 'Не удалось скачать файл')
        return

    # Сохраняем файл
    with open(filename, 'wb') as f:
        f.write(response.content)

    # Проверяем читаемость файла
    try:
        pd.read_excel(filename)
    except Exception:
        logger.exception('Не удалось прочитать файл (user_id=%s)', user_id)
        send_message(vk, user_id, 'Не удалось прочитать файл')
        os.remove(filename)
        return

    logger.info('Файл отгрузок сохранён и читается (user_id=%s)', user_id)

    # Сохраняем данные о пользователе
    user_data[user_id] = filename

    if user_id in user_fio:
        answer(event, vk)
    # Запросим ФИО у новых пользователей
    else:
        waiting_fio.add(user_id)
        send_message(vk, user_id,
                     'Файл принят, теперь отправьте своё ФИО (Как в файле). '
                     'Сохраним его на будущее, чтобы больше не спрашивать')


def answer(event, vk):
    user_id = event.user_id
    text = event.text.strip()

    # Команда "Изменить ФИО"
    if text.lower() == 'изменить фио':
        waiting_fio.add(user_id)
        send_message(vk, user_id, 'Отправьте новое ФИО (Как в файле)')
        return

    # Записываем новое ФИО
    if user_id in waiting_fio:
        # Если есть старое ФИО, удаляем
        if user_id in user_fio:
            del user_fio[user_id]
        user_fio[user_id] = text
        waiting_fio.remove(user_id)
        logger.info('ФИО сохранено (user_id=%s)', user_id)
        send_message(vk, user_id, f'Новое ФИО "{text}" сохранено')
        # Если мы запрашивали ФИО после получения документа
        if user_id in user_data:
            answer(event, vk)
        return

    # Если пользователь ещё не скидывал файл отгрузок
    if user_id not in user_data:
        send_message(vk, user_id,
                     'Сначала отправьте Excel‑файл со списком отгрузок')
        return

    if PVZ_MAPPING is None:
        logger.warning('Не удалось сформировать список адресов (user_id=%s)',
                       user_id)
        send_message(vk, user_id, 'Не удалось загрузить список адресов ПВЗ, '
                                  'адреса не будут добавлены')

    # Формируем данные для ответа
    filename = None
    try:
        filename = user_data[user_id]
        entered_name = user_fio[user_id]
        shipment_df = pd.read_excel(filename)
        mask = (shipment_df[COURIER_FIO_COLUMN]
                .str.split().str.join(' ').str.lower()
                == ' '.join(entered_name.split()).lower())
        filtered_df = shipment_df[mask].copy()
        if filtered_df.empty:
            send_message(vk, user_id,
                         f'В файле не нашлось строчек "{entered_name}"')
            return
        else:
            if PVZ_MAPPING:
                if MAIN_PVZ_CODE_COLUMN not in filtered_df.columns:
                    logger.warning('Нет столбца "%s" с номерами ПВЗ. '
                                   'Возможно, поменялась конфигурация '
                                   'Excel‑файла со списком отгрузок',
                                   MAIN_PVZ_CODE_COLUMN)
                    send_message(vk, user_id,
                                 'Не могу добавить адреса: Возможно, '
                                 'поменялась конфигурация Excel‑файла '
                                 'со списком отгрузок')
                    # Тогда продолжаем без адресов
                # Добавляем адреса
                else:
                    filtered_df[NEW_ADDRESS_COLUMN] = (
                        filtered_df[MAIN_PVZ_CODE_COLUMN]
                        .map(PVZ_MAPPING)
                        .fillna('Адрес не найден')
                    )
            else:
                filtered_df[NEW_ADDRESS_COLUMN] = 'Адрес не найден'

            # Сортируем отгрузки по номеру ячейки
            filtered_df = (
                filtered_df
                .assign(_sort_key=filtered_df['Ячейки'].map(cells_sort_key))
                .sort_values(by='_sort_key')
                .drop(columns='_sort_key')
            )

            # Формируем отгрузки в текстовый формат
            lines = []
            for _, row in filtered_df.iterrows():
                cells = row['Ячейки']
                target = row['Получатели']
                address = row['Адрес ПВЗ']
                if len(address) > 40:
                    # Обрезаем адрес до 40 последних символов
                    address = f'[ ...{address[-40:]} ]'
                else:
                    address = f'[ {address} ]'
                lines.append(f'{cells}\n{target}\n{address}\n')
            message_text = (f'Курьер:\n{entered_name}\n\n'
                            + f'{filename}\n\n'
                            + '\n'.join(lines))

            send_message(vk, user_id, message_text)
            logger.info('Отгрузки отправлены (user_id=%s)', user_id)

    except Exception:
        logger.exception('Ошибка обработки файла (user_id=%s, filename=%s)',
                         user_id, filename)
        send_message(vk, user_id, 'Ошибка обработки файла')
    finally:
        # Очистка состояния пользователя
        if user_id in user_data:
            del user_data[user_id]
        # Очистка временных файлов
        if filename and os.path.exists(filename):
            try:
                os.remove(filename)
            except OSError:
                logger.exception('Не удалось удалить файл '
                                 '(user_id=%s, filename=%s)',
                                 user_id, filename)


def main():
    global PVZ_MAPPING

    load_dotenv()
    setup_logging()
    PVZ_MAPPING = load_pvz_mapping()

    vk_session = vk_api.VkApi(token=os.getenv('TOKEN'))
    vk = vk_session.get_api()

    logger.info('Бот запущен')
    print('[i] Чтобы остановить бота, нажмите Ctrl+C')

    try:
        for event in VkLongPoll(vk_session).listen():
            if event.type == VkEventType.MESSAGE_NEW and event.to_me:
                try:
                    if event.attachments:
                        handle_attachments(event, vk)
                    else:
                        answer(event, vk)
                except Exception:
                    logger.exception('Необработанная ошибка при обработке '
                                     'события (user_id=%s)', event.user_id)
    except KeyboardInterrupt:
        logger.info('Бот остановлен')


if __name__ == '__main__':
    main()
