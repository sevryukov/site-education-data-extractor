import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl.styles import Alignment
import re

# Функция для очистки текста от спецсимволов, которые не "переваривает" Excel
def clean_string(s):
    return re.sub(r'[\000-\010]|[\013-\014]|[\016-\037]', '', s)

# Умный разбор HTML-таблицы с учетом объединенных ячеек (rowspan / colspan)
def extract_table(table):
    rows = table.find_all('tr')
    max_cols = 0
    for r in rows:
        cells = r.find_all(['td', 'th'])
        cols_in_row = sum(int(c.get('colspan', 1)) for c in cells)
        max_cols = max(max_cols, cols_in_row)
        
    grid = [[None] * max_cols for _ in range(len(rows))]
    
    for i, row in enumerate(rows):
        cells = row.find_all(['td', 'th'])
        col_idx = 0
        for cell in cells:
            # Пропускаем ячейки, которые уже заполнены из-за rowspan
            while col_idx < max_cols and grid[i][col_idx] is not None:
                col_idx += 1
            if col_idx >= max_cols:
                break
                
            rowspan = int(cell.get('rowspan', 1))
            colspan = int(cell.get('colspan', 1))
            
            links = cell.find_all('a', href=True)
            text = cell.get_text(separator=" ", strip=True)
            text = clean_string(text)
            
            # Обработка ссылок
            if links:
                if len(links) == 1: # Если ссылка одна, делаем из неё кликабельную формулу Excel
                    href = links[0]['href']
                    if href.startswith('/'): 
                        href = "https://spbu.ru" + href
                    clean_text = text.replace('"', '""')
                    if not clean_text: 
                        clean_text = "Документ"
                        
                    # Excel ограничивает длину внутренних строк в формулах (255 символов)
                    if len(href) < 255 and len(clean_text) < 255:
                        val = f'=HYPERLINK("{href}", "{clean_text}")'
                    else:
                        val = f"{text}\n{href}"
                else: # Если ссылок несколько, аккуратно собираем их в столбик в одной ячейке
                    link_texts = []
                    for a in links:
                        href = a['href']
                        if href.startswith('/'): 
                            href = "https://spbu.ru" + href
                        a_text = clean_string(a.get_text(strip=True)) or "Документ"
                        link_texts.append(f"{a_text}: {href}")
                    val = text + "\n" + "\n".join(link_texts)
            else:
                val = text
                
            # Заполняем "сетку" с учетом объединений
            for r in range(rowspan):
                for c in range(colspan):
                    if i + r < len(rows) and col_idx + c < max_cols:
                        grid[i+r][col_idx+c] = val
                        
            col_idx += colspan
            
    return grid

def main():
    url = "https://spbu.ru/sveden/education"
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    
    print("Скачивание страницы (это может занять несколько секунд)...")
    response = requests.get(url, headers=headers)
    response.raise_for_status()

    soup = BeautifulSoup(response.content, 'html.parser')
    tables = soup.find_all('table')
    print(f"Найдено таблиц на странице: {len(tables)}")

    excel_filename = "spbu_education_filtered.xlsx"

    with pd.ExcelWriter(excel_filename, engine='openpyxl') as writer:
        for idx, table in enumerate(tables):
            grid = extract_table(table)
            if not grid or len(grid) < 2:
                continue
                
            raw_headers = grid[0]
            unique_headers =[]
            
            # Формируем уникальные имена столбцов для Pandas
            for i, h in enumerate(raw_headers):
                base = h if h and not str(h).startswith('=HYPERLINK') else f"Колонка_{i+1}"
                base = str(base)[:70].replace('\n', ' ') # Укорачиваем длинные заголовки
                h_unique = base
                count = 1
                while h_unique in unique_headers:
                    h_unique = f"{base} ({count})"
                    count += 1
                unique_headers.append(h_unique)
                
            df = pd.DataFrame(grid[1:], columns=unique_headers)
            sheet_name = f"Таблица_{idx+1}"
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            # Наводим красоту через openpyxl
            worksheet = writer.sheets[sheet_name]
            
            # Включаем фильтры для всех колонок
            worksheet.auto_filter.ref = worksheet.dimensions
            
            # Делаем выравнивание по верхнему краю и включаем перенос по словам
            for row in worksheet.iter_rows():
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical='top')
                    
            # Автоматически подгоняем ширину колонок
            for col in worksheet.columns:
                max_length = 0
                col_letter = col[0].column_letter
                for cell in col:
                    if cell.value:
                        val_str = str(cell.value)
                        if val_str.startswith('=HYPERLINK'):
                            # Ищем текст самой гиперссылки для расчета длины
                            parts = val_str.split('", "')
                            if len(parts) == 2:
                                max_length = max(max_length, len(parts[1].rstrip('")')))
                        else:
                            # Учитываем многострочные ячейки
                            lines = val_str.split('\n')
                            max_length = max(max_length, max(len(line) for line in lines))
                
                # Задаем ширину (ограничиваем максимум 50 символами, чтобы не было гигантских ячеек)
                worksheet.column_dimensions[col_letter].width = min(max_length + 2, 50)

    print(f"\nГотово! Данные успешно сохранены в файл: {excel_filename}")

if __name__ == "__main__":
    main()