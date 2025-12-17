
import os
import requests
from bs4 import BeautifulSoup
import pandas as pd

import re
from io import BytesIO
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage


def get_game_urls_from_search_new(search_url):
    """
    Извлекает URL-адреса игр со страницы поиска Steam,
    отфильтрованные по признаку '2026' в дате выхода на странице поиска.
    Пробует получить URL только с первой доступной страницы.
    """
    urls = []
    total_2026_games_found = 0 # Счетчик найденных игр с 2026 на страницах поиска
    page_num = 0# Ограничение на одну страницу
    while True:
        print(f"Получение URL со страницы поиска {page_num + 1}...")
        current_url = f"{search_url}&page={page_num + 1}"
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        }
        try:
            response = requests.get(current_url, headers=headers)
            response.raise_for_status()
        except requests.exceptions.RequestException as e:
            print(f"Ошибка при запросе к странице поиска {page_num + 1}: {e}")
            break

        soup = BeautifulSoup(response.text, 'html.parser')
        search_rows = soup.find_all('a', class_='search_result_row')

        if not search_rows:
             print(f"Больше не найдено результатов на странице {page_num + 1}.")
             break

        found_2026_on_page = False
        for row in search_rows:
            release_div = row.find('div', class_='search_released')
            if release_div:
                release_text = release_div.text.strip()
                if '2026' in release_text:
                    href = row.get('href')
                    if href and 'app/' in href:
                        app_id_match = re.search(r'/app/(\d+)/', href)
                        if app_id_match:
                            app_id = app_id_match.group(1)
                            full_url = f"https://store.steampowered.com/app/{app_id}/" # Исправлена ошибка в URL
                            if full_url not in urls:
                                urls.append(full_url)
                                found_2026_on_page = True
                                total_2026_games_found += 1 # Увеличиваем счетчик

        if found_2026_on_page:
             print(f"  Найдено потенциальных игр с '2026' на странице {page_num + 1}. Всего накоплено: {total_2026_games_found}.")
        else:
             print(f"  На странице {page_num + 1} не найдено игр с датой '2026'.")

        page_num += 1



    print(f"Всего найдено потенциальных игр с '2026' на страницах поиска: {total_2026_games_found}")
    return urls

def get_steam_game_info(url):
    """
    Получает информацию о дате выхода, разработчике, издателе, языках и URL изображения
    с конкретной страницы игры Steam по URL.
    Проверяет, соответствует ли игра критериям: статус "Coming Soon", Q1 2026 или дата в Q1 2026.
    Возвращает словарь с информацией или None в случае ошибки или несоответствия.
    """
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
        }
        response = requests.get(url, headers=headers)
        response.raise_for_status()

        soup = BeautifulSoup(response.text, 'html.parser')

        # --- 1. Извлечение Названия Игры ---
        app_name_div = soup.find('div', {'id': 'appHubAppName', 'class': 'apphub_AppName'})
        app_name = "Unknown"
        if app_name_div:
            app_name = app_name_div.get_text(strip=True)
            if not app_name:
                app_name = "Unknown"

        # --- 2. Извлечение URL изображения-заголовка ---
        header_img = soup.find('img', class_='game_header_image_full')
        image_url = "Not Found"
        if header_img:
            image_url = header_img.get('src')
            if not image_url:
                image_url = "Not Found"

        # --- 3. Извлечение Жанра ---
        genre_div = soup.find('b', string=re.compile(r'Жанр:|Genre:', re.IGNORECASE))
        genre_list = []
        if genre_div:
            span_with_genres = genre_div.find_next_sibling('span')
            if span_with_genres:
                genre_links = span_with_genres.find_all('a')
                genre_list = [link.get_text(strip=True) for link in genre_links]
        genres = ", ".join(genre_list) if genre_list else "Not Available"

        # --- 4. Извлечение Даты Выхода ---
        release_date_elem = soup.find('b', string=re.compile(r'Дата выхода:|Release Date:', re.IGNORECASE))
        release_date = "Unknown"
        if release_date_elem:
            next_elem = release_date_elem.next_sibling
            if next_elem and hasattr(next_elem, 'strip'):
                 release_date = next_elem.strip()
        else:
            release_date_div = soup.find('div', class_='release_date')
            if release_date_div:
                date_elem = release_date_div.find('div', class_='date')
                if date_elem:
                    release_date = date_elem.text.strip()

        # --- 5. Извлечение Разработчика ---
        dev_row = soup.find('div', class_='dev_row', string=re.compile(r'Разработчик:|Developer:', re.IGNORECASE))
        developer = "Unknown"
        if dev_row:
            link = dev_row.find_next_sibling('a')
            if link:
                developer = link.get_text(strip=True)
        else:
            dev_summary_div = soup.find('div', id='developers_list')
            if dev_summary_div:
                dev_link = dev_summary_div.find('a')
                if dev_link:
                    developer = dev_link.get_text(strip=True)
            else:
                grid_labels = soup.find_all('div', class_='grid_label')
                for label in grid_labels:
                    if 'Разработчик' in label.text or 'Developer' in label.text:
                        content_div = label.find_next_sibling('div', class_='grid_content')
                        if content_div:
                            link = content_div.find('a')
                            if link:
                                developer = link.get_text(strip=True)
                                break

        # --- 6. Извлечение Издателя ---
        pub_row = soup.find('div', class_='dev_row', string=re.compile(r'Издатель:|Publisher:', re.IGNORECASE))
        publisher = "Unknown"
        if pub_row:
            link = pub_row.find_next_sibling('a')
            if link:
                publisher = link.get_text(strip=True)
        else:
            grid_labels = soup.find_all('div', class_='grid_label')
            for label in grid_labels:
                if 'Издатель' in label.text or 'Publisher' in label.text:
                    content_div = label.find_next_sibling('div', class_='grid_content')
                    if content_div:
                        link = content_div.find('a')
                        if link:
                            publisher = link.get_text(strip=True)
                            break
            if publisher == "Unknown":
                 pub_row_alt = soup.find('div', class_='dev_row')
                 if pub_row_alt and ('Издатель:' in pub_row_alt.text or 'Publisher:' in pub_row_alt.text):
                     pub_link_alt = pub_row_alt.find('a')
                     if pub_link_alt:
                         publisher = pub_link_alt.get_text(strip=True)

        # --- 7. Извлечение Языков ---
        lang_table = soup.find('div', id='languageTable')
        languages = []
        if lang_table:
            rows = lang_table.find_all('tr')[1:] # Пропускаем заголовок
            for row in rows:
                cols = row.find_all(['td', 'th'])
                if len(cols) >= 4:
                    lang_name = cols[0].get_text(strip=True)
                    interface_raw = cols[1].decode_contents() if cols[1].find('span') else ''
                    audio_raw = cols[2].decode_contents() if cols[2].find('span') else ''
                    subtitles_raw = cols[3].decode_contents() if cols[3].find('span') else ''
                    # Проверяем наличие галочки или подобного символа
                    interface = 'Yes' if ('✔' in interface_raw or '✓' in interface_raw) else 'No'
                    audio = 'Yes' if ('✔' in audio_raw or '✓' in audio_raw) else 'No'
                    subtitles = 'Yes' if ('✔' in subtitles_raw or '✓' in subtitles_raw) else 'No'
                    languages.append({
                        'Language': lang_name,
                        'Interface': interface,
                        'Audio': audio,
                        'Subtitles': subtitles
                    })

        # --- Проверка условий ---
        soon_pattern = re.compile(r'Coming Soon|Soon|Скоро выйдет|Coming Soon', re.IGNORECASE)
        q1_2026_pattern = re.compile(r'Q1\s+2026|1й\s+квартал\s+2026|1-й\s+квартал\s+2026', re.IGNORECASE)
        # Паттерн для даты в формате месяц/год (Jan 2026, January 2026, Feb 2026, February 2026, Mar 2026, March 2026)
        month_year_2026_pattern = re.compile(r'(Jan\.?|January|Feb\.?|February|Mar\.?|March)\s+2026', re.IGNORECASE)
        # Паттерн для конкретной даты (например, 15 Jan 2026, Jan 15, 2026)
        specific_date_2026_pattern = re.compile(r'(\d{1,2}\s+(Jan\.?|January|Feb\.?|February|Mar\.?|March)\s+2026|(Jan\.?|January|Feb\.?|February|Mar\.?|March)\s+\d{1,2},?\s+2026)', re.IGNORECASE)

        is_soon = bool(soon_pattern.search(release_date))
        is_q1_2026 = bool(q1_2026_pattern.search(release_date))
        is_month_year_q1 = bool(month_year_2026_pattern.search(release_date))
        is_specific_date_q1 = bool(specific_date_2026_pattern.search(release_date))

        is_valid_soon_or_date = False

        if is_soon or is_q1_2026:
            is_valid_soon_or_date = True
        elif is_month_year_q1 or is_specific_date_q1:
            # Проверяем конкретную дату, если она есть
            specific_date_match = specific_date_2026_pattern.search(release_date)
            if specific_date_match:
                try:
                    parsed_date_str = specific_date_match.group(0)
                    # Пробуем разные форматы
                    pd_date = pd.to_datetime(parsed_date_str, format='%d %b %Y', errors='coerce')
                    if pd_date is pd.NaT:
                         pd_date = pd.to_datetime(parsed_date_str, format='%d %B %Y', errors='coerce')
                    if pd_date is pd.NaT:
                         pd_date = pd.to_datetime(parsed_date_str, format='%B %d, %Y', errors='coerce')
                    if pd_date is pd.NaT:
                         pd_date = pd.to_datetime(parsed_date_str, format='%B %d %Y', errors='coerce')

                    if pd_date is not pd.NaT:
                        # Проверяем, что это 2026 год и месяц в диапазоне 1-3 (январь-март)
                        if pd_date.year == 2026 and 1 <= pd_date.month <= 3:
                            is_valid_soon_or_date = True
                except:
                    # Если не получилось распарсить, но формат подходит (Jan/Feb/Mar 2026), то считаем Q1
                    is_valid_soon_or_date = True
            else:
                # Если это просто месяц/год (Jan 2026), и не "Soon", то считаем Q1
                is_valid_soon_or_date = True

        if is_valid_soon_or_date:
            return {
                'URL': url,
                'Game_Name': app_name,
                'Image_URL': image_url,
                'Genre': genres, # Добавлено
                'Release_Date': release_date,
                'Developer': developer,
                'Publisher': publisher,
                'Languages': languages, # Список словарей
            }

    except requests.exceptions.RequestException as e:
        print(f"Ошибка при запросе к {url}: {e}")
    except Exception as e:
        print(f"Ошибка при парсинге {url}: {e}")
    return None

def ensure_file_deleted(filename):
    """Функция удаляет файл, если он существует."""
    if os.path.exists(filename):
        try:
            os.remove(filename)
            print(f"Существующий файл '{filename}' удален.")
        except OSError as e:
            print(f"Ошибка при удалении файла '{filename}': {e}")

def save_results_with_images(df, filename):
    """
    Сохраняет DataFrame в Excel с изображениями в колонке Image_URL и форматированием.
    Изображения масштабируются под заданные размеры ячейки (высота 68px, ширина 19.73 символов) и вставляются без рамки.
    """
    # Вызываем функцию для удаления файла, если он существует
    ensure_file_deleted(filename)

    wb = Workbook()
    ws = wb.active
    ws.title = "Steam Games Q1 2026"

    # Получаем заголовки и данные из DataFrame
    rows = dataframe_to_rows(df, index=False, header=True)

    # Записываем данные в лист
    for r_idx, row in enumerate(rows, 1): # начинаем с 1
        for c_idx, value in enumerate(row, 1): # начинаем с 1
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            if r_idx == 1: # Если это заголовок
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")

    # Обработка колонки с изображениями (теперь это третья колонка - 'Image_URL')
    image_col_idx = 3 # Индекс колонки с URL изображений (начиная с 1)
    image_col_letter = get_column_letter(image_col_idx)

    # --- НАСТРОЙКА РАЗМЕРОВ ЯЧЕЙКИ ---
    # Жестко устанавливаем ширину столбца с изображениями
    ws.column_dimensions[image_col_letter].width = 19.73  # Ширина в "символах"

    # Найдем индекс колонки 'Interface_Languages'
    lang_col_idx = None
    for idx, col_name in enumerate(df.columns, 1):
        if col_name == 'Interface_Languages':
            lang_col_idx = idx
            break

    if lang_col_idx:
        lang_col_letter = get_column_letter(lang_col_idx)
        # Установим ширину колонки 'Interface_Languages' в 590 пикселей
        # Приблизительный коэффициент: 1 символ ширины столбца ~ 7.5 пикселей
        approx_width_chars = 590 / 7.5
        ws.column_dimensions[lang_col_letter].width = approx_width_chars

    # Найдем индекс колонки 'Audio_Languages'
    audio_col_idx = None
    for idx, col_name in enumerate(df.columns, 1):
        if col_name == 'Audio_Languages':
            audio_col_idx = idx
            break

    if audio_col_idx and lang_col_idx:
        audio_col_letter = get_column_letter(audio_col_idx)
        # Установим ширину колонки 'Audio_Languages' такой же, как 'Interface_Languages'
        ws.column_dimensions[audio_col_letter].width = ws.column_dimensions[get_column_letter(lang_col_idx)].width

    # Найдем индекс колонки 'Subtitles_Languages'
    subtitles_col_idx = None
    for idx, col_name in enumerate(df.columns, 1):
        if col_name == 'Subtitles_Languages':
            subtitles_col_idx = idx
            break

    if subtitles_col_idx and lang_col_idx:
        subtitles_col_letter = get_column_letter(subtitles_col_idx)
        # Установим ширину колонки 'Subtitles_Languages' такой же, как 'Interface_Languages'
        ws.column_dimensions[subtitles_col_letter].width = ws.column_dimensions[get_column_letter(lang_col_idx)].width

    # Устанавливаем ширину для других колонок
    other_col_width = 25
    for col_letter in [get_column_letter(i) for i in range(1, ws.max_column + 1) if i not in [image_col_idx, lang_col_idx, audio_col_idx, subtitles_col_idx]]:
        ws.column_dimensions[col_letter].width = other_col_width

    # --- НАСТРОЙКА ИЗОБРАЖЕНИЙ ---
    # Начинаем с 2 строки, т.к. 1 - заголовки
    for row_num in range(2, ws.max_row + 1):
        cell = ws.cell(row=row_num, column=image_col_idx)
        img_url = cell.value

        if img_url and img_url != "Not Found":
            try:
                response = requests.get(img_url)
                response.raise_for_status()
                img_data = BytesIO(response.content)

                # Загружаем изображение с помощью Pillow
                pil_img = PILImage.open(img_data)

                # --- МАСШТАБИРОВАНИЕ ИЗОБРАЖЕНИЯ ПОД ЯЧЕЙКУ ---
                # Целевые размеры в пикселях (жестко заданы)
                target_height_px = 68  # Высота строки в пикселях
                # Ширину рассчитываем исходя из того, что 1 символ ~ 7.5 пикселей (это приблизительное значение)
                # Для 19.73 символов: 19.73 * 7.5 = 147.975 -> округляем до 148
                target_width_px = int(19.73 * 7.5)  # Ширина в пикселях

                # Растягиваем изображение под целевые размеры с помощью Pillow
                resized_pil_img = pil_img.resize((target_width_px, target_height_px), PILImage.Resampling.LANCZOS)

                # Сохраняем измененное изображение в BytesIO
                resized_img_io = BytesIO()
                resized_pil_img.save(resized_img_io, format='PNG')
                resized_img_io.seek(0)

                # Создаем изображение openpyxl из BytesIO
                xl_img = XLImage(resized_img_io)

                # Устанавливаем высоту строки (в пунктах, 1 пиксель ~ 0.75 пункта)
                ws.row_dimensions[row_num].height = target_height_px * 0.75

                # Добавляем изображение в ячейку
                ws.add_image(xl_img, cell.coordinate)

            except Exception as e:
                print(f"Ошибка при обработке или вставке изображения {img_url} в строку {row_num}: {e}")
                # Устанавливаем высоту строки даже при ошибке
                ws.row_dimensions[row_num].height = target_height_px * 0.75

    # Устанавливаем высоту для строк без изображений (те, где была ошибка или "Not Found")
    for row_num in range(2, ws.max_row + 1):
        if not ws.row_dimensions[row_num].height:
             ws.row_dimensions[row_num].height = 68 * 0.75  # Устанавливаем стандартную высоту

    # Выравнивание текста в ячейках
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            # Проверяем, находится ли ячейка в колонке 'Interface_Languages'
            if cell.column == lang_col_idx and cell.row > 1: # Пропускаем заголовок
                # Устанавливаем шрифт размером 8
                cell.font = Font(size=8)
            # Проверяем, находится ли ячейка в колонке 'Audio_Languages'
            if cell.column == audio_col_idx and cell.row > 1: # Пропускаем заголовок
                # Устанавливаем шрифт размером 8
                cell.font = Font(size=8)
            # Проверяем, находится ли ячейка в колонке 'Subtitles_Languages'
            if cell.column == subtitles_col_idx and cell.row > 1: # Пропускаем заголовок
                # Устанавливаем шрифт размером 8
                cell.font = Font(size=8)

    try:
        wb.save(filename)
        print(f"Файл {filename} сохранен с изображениями, точно вставленными в ячейки (высота 68px, ширина 19.73 символов), без белой рамки, и форматированием. Ширина колонки 'Interface_Languages' установлена в 590 пикселей, шрифт в этой колонке - 8.")
    except PermissionError:
        print(f"Ошибка: Нет доступа к файлу '{filename}'. Убедитесь, что файл не открыт в Excel и у вас есть права на запись в папку.")


def main():
    """
    Основная функция: ищет игры на Steam, отвечающие критериям (Q1 2026), через страницу поиска.
    Сохраняет результаты в таблицу Excel с изображениями.
    """
    search_url_base = "https://store.steampowered.com/search/?os=win&filter=popularwishlist&ndl=1&ignore_preferences=1"
    print(f"Начинаю поиск игр по URL: {search_url_base}")

    game_urls = get_game_urls_from_search_new(search_url_base) # Установлено ограничение max_pages = 1

    if not game_urls:
        print("Не удалось извлечь URL-адреса игр из результатов поиска.")
        return

    print(f"Найдено {len(game_urls)} потенциальных URL для проверки деталей.")
    results = []
    for i, url in enumerate(game_urls):
        print(f"Обработка {i+1}/{len(game_urls)}: {url}")
        info = get_steam_game_info(url)
        if info:
            results.append(info)


    if results:
        print(f"\n--- Найдено {len(results)} игр, подходящих под критерии (Q1 2026) ---")
        summary_data = []
        for res in results:
            # Фильтруем языки по типу поддержки
            langs_interface = [lang['Language'] for lang in res['Languages'] if lang['Interface'] == 'Yes']
            langs_audio = [lang['Language'] for lang in res['Languages'] if lang['Audio'] == 'Yes']
            langs_subtitles = [lang['Language'] for lang in res['Languages'] if lang['Subtitles'] == 'Yes']

            # Формируем строки с языками
            interface_lang_str = ", ".join(langs_interface) if langs_interface else "Not Available"
            audio_lang_str = ", ".join(langs_audio) if langs_audio else "Not Available"
            subtitles_lang_str = ", ".join(langs_subtitles) if langs_subtitles else "Not Available"

            summary_data.append({
                'URL': res['URL'],
                'Game_Name': res['Game_Name'],
                'Image_URL': res['Image_URL'],
                'Genre': res['Genre'], # Добавлено
                'Release_Date': res['Release_Date'],
                'Developer': res['Developer'],
                'Publisher': res['Publisher'],
                'Interface_Languages': interface_lang_str, # Изменено
                'Audio_Languages': audio_lang_str,         # Новое
                'Subtitles_Languages': subtitles_lang_str   # Новое
            })

        summary_df = pd.DataFrame(summary_data)

        output_filename_xlsx = "steam_games_Q1_2026_formatted.xlsx"

        # Сохраняем с изображениями и форматированием
        save_results_with_images(summary_df, output_filename_xlsx)

        print("\n--- Предварительный просмотр таблицы (без изображений) ---")
        print(summary_df)
    else:
        print("\n--- Не найдено игр, подходящих под критерии (Q1 2026) ---")

if __name__ == "__main__":
    main() 
