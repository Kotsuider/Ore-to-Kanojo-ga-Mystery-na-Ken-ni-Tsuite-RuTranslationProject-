# -*- coding: utf-8 -*-
"""
KAG Scenario Excel/Markdown Tool
Инструмент для извлечения и обратной вставки текста KAG (.ks) сценариев 
в Excel (.xlsx) или Markdown (.md) форматы.

Команды:
  python ks_excel_tool.py extract <input_dir_or_file> [output.xlsx]
  python ks_excel_tool.py insert <input_xlsx_or_md_or_dir> <scenario_dir> [output_dir]

Особенности:
  - ОДИН ФАЙЛ = ОДИН ЛИСТ В EXCEL / ОДИН MD ФАЙЛ
  - Столбцы: ID, Character, Original, TL, TLE
  - Поддержка импорта из .xlsx и .md файлов
  - При импорте из папки: обрабатываются все .md файлы
"""

import os
import sys
import glob
import re
import argparse
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# Символы, с которых запрещено начинать новую строку
NO_START_CHARS = set(".,!?:;…)]}\"'» \t\r\n―-~")

# Замены для совместимости с CP932
SJIS_REPLACEMENTS = {
    # Двойные кавычки
    '«': '"',
    '»': '"',
    '„': '"',   # ← ВОТ ОНА, \u201e, нижняя немецкая кавычка
    '”': '"',   # правая двойная фигурная
    '“': '"',   # левая двойная фигурная
    '‟': '"',   # верхняя двойная
    # Одиночные кавычки
    '‘': "'",   # левая одиночная фигурная
    '’': "'",   # правая одиночная фигурная (часто появляется как "умный" апостроф)
    '‚': "'",   # нижняя одиночная
    '‛': "'",   # верхняя одиночная
    '‹': '<',   # одинарная левая угловая
    '›': '>',   # одинарная правая угловая
    # Прочее
    '—': '―',
    '–': '―',
    '…': '...',
    '№': 'No.',
    '©': '(C)',
    '®': '(R)',
    '™': '(TM)',
    '°': '度',   # градусы → иероглиф "до"
    '′': "'",    # штрих (минуты/футы)
    '″': '"',    # двойной штрих (секунды/дюймы)
}
def normalize_for_cp932(text: str) -> str:
    """Нормализует символы под японскую кодировку CP932."""
    if not text:
        return ""
    for k, v in SJIS_REPLACEMENTS.items():
        text = text.replace(k, v)
    return text

def wrap_text_kag(text: str, max_len: int = 50) -> list:
    """
    Разбивает текст на строки длиной не более max_len.
    Соблюдает границы слов и предотвращает висячую пунктуацию.
    Возвращает список строк. На концах строк (кроме последней) добавляется [r].
    """
    text = text.replace('\r\n', ' ').replace('\n', ' ').strip()
    if not text:
        return []
    
    words = text.split()
    lines = []
    current_line = ""
    
    for word in words:
        if not current_line:
            current_line = word
        elif (len(current_line) + len(word) <= max_len + 4):
            current_line += " " + word
        else:
            lines.append(current_line)
            current_line = word
    
    if current_line:
        lines.append(current_line)
    
    # Защита от висячей пунктуации
    i = 1
    while i < len(lines):
        line = lines[i]
        if line and line[0] in NO_START_CHARS:
            punct = ""
            while line and line[0] in NO_START_CHARS:
                punct += line[0]
                line = line[1:]
            lines[i - 1] += punct
            lines[i] = line.lstrip()
            if not lines[i]:
                lines.pop(i)
                continue
        i += 1
    
    # Добавляем [r] на все строки, кроме последней
    result = []
    for idx, l in enumerate(lines):
        if idx < len(lines) - 1:
            result.append(l + "[r]")
        else:
            result.append(l)
    
    return result

def extract_character(tag_content: str) -> str:
    """Извлекает имя персонажа из тега перед репликой."""
    tag = tag_content.strip()
    if tag == '無':
        return ""
    
    # Ищем textname="..." или textname=XYZ
    m = re.search(r'textname=(?:"([^"]+)"|([^\s\]]+))', tag)
    if m:
        return m.group(1) or m.group(2) or ""
    
    # Первое слово тега (обычно имя персонажа)
    parts = tag.split()
    if parts:
        first = parts[0]
        # Исключаем системные KAG-теги
        if first not in ['translation', 'bgm_play', 'bgm_fadeout', 'ＥＶ', 'ＳＥ', '音楽', 'stopse', 'se_play']:
            return first
    
    # Если есть voicename="..."
    m_voice = re.search(r'voicename=(?:"([^"]+)"|([^\s\]]+))', tag)
    if m_voice:
        return m_voice.group(1) or m_voice.group(2) or ""
    
    return ""

def parse_ks_file(filepath: str):
    """
    Разбирает .ks файл и возвращает список строк (без символов перевода строки)
    и список текстовых блоков.
    """
    with open(filepath, 'r', encoding='cp932', errors='replace') as f:
        content = f.read()
    
    lines = content.splitlines()
    blocks = []
    block_id = 1
    current_char = ""
    speaker_idx = -1
    in_text = False
    current_lines = []
    start_idx = -1
    
    for idx, raw_line in enumerate(lines):
        line = raw_line.strip()
        
        # Пропуск пустых строк, комментариев и меток перехода
        if not line or line.startswith(';') or line.startswith('*') or line.startswith('@'):
            continue
        
        # Обработка KAG тегов в квадратных скобках
        if line.startswith('[') and line.endswith(']'):
            tag = line[1:-1].strip()
            
            if tag in ('np', 'p'):
                # Конец текстового блока
                if current_lines:
                    # Склеиваем строки: если строка оканчивалась на [r], убираем [r]
                    merged_parts = []
                    for s in current_lines:
                        if s.endswith('[r]'):
                            merged_parts.append(s[:-3])
                        else:
                            merged_parts.append(s)
                    full_text = "".join(merged_parts)
                    
                    if full_text:
                        blocks.append({
                            'block_id': block_id,
                            'character': current_char,
                            'text': full_text,
                            'start_idx': start_idx,
                            'end_idx': idx,
                            'speaker_line_idx': speaker_idx
                        })
                        block_id += 1
                    
                    current_lines = []
                    in_text = False
                    current_char = ""
                    speaker_idx = -1
                continue
            
            # Проверяем, не тег ли это говорящего
            char_name = extract_character(tag)
            if char_name:
                current_char = char_name
                speaker_idx = idx
            elif tag == '無':
                current_char = ""
                speaker_idx = idx
            continue
        
        # Обычная текстовая строка сценария
        if not in_text:
            in_text = True
            start_idx = idx
        
        current_lines.append(line)
    
    # Обработка последнего блока, если файл не заканчивается на [p] или [np]
    if current_lines:
        merged_parts = []
        for s in current_lines:
            if s.endswith('[r]'):
                merged_parts.append(s[:-3])
            else:
                merged_parts.append(s)
        full_text = "".join(merged_parts)
        
        if full_text:
            blocks.append({
                'block_id': block_id,
                'character': current_char,
                'text': full_text,
                'start_idx': start_idx,
                'end_idx': len(lines),
                'speaker_line_idx': speaker_idx
            })
    
    return lines, blocks

def parse_md_file(filepath: str) -> dict:
    """
    Парсит Markdown таблицу и возвращает словарь переводов.
    Формат: | ID | Character | Original | TL | TLE |
    """
    translations = {}
    
    with open(filepath, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    
    for line in lines:
        line = line.strip()
        if not line or not line.startswith('|'):
            continue
        
        # Разделяем по |
        parts = line.split('|')
        # Убираем пустые элементы в начале и конце
        parts = [p.strip() for p in parts[1:-1]]
        
        # Пропускаем заголовок и разделитель
        if not parts or parts[0] == 'ID' or parts[0].startswith('-'):
            continue
        
        try:
            block_id = int(parts[0])
            # parts: [ID, Character, Original, TL, TLE]
            tl = parts[3] if len(parts) > 3 else ""
            tle = parts[4] if len(parts) > 4 else ""
            
            has_trans = bool(tl or tle)
            chosen_text = tl if tl else tle
            
            if has_trans:
                translations[block_id] = (has_trans, chosen_text)
        except (ValueError, IndexError):
            continue
    
    return translations

def sanitize_sheet_name(name: str) -> str:
    """Очищает имя листа от недопустимых символов Excel и обрезает до 31 символа."""
    cleaned = re.sub(r'[\/*?:\[\]]', '_', name)
    return cleaned[:31]

def cmd_extract(input_path: str, output_excel: str):
    """Извлечение текста сценариев в файл Excel (один файл = один лист)."""
    if os.path.isfile(input_path):
        files = [input_path]
    elif os.path.isdir(input_path):
        files = sorted(glob.glob(os.path.join(input_path, "*.ks")))
    else:
        print(f"Ошибка: Путь не найден: {input_path}")
        return
    
    if not files:
        print(f"Не найдено .ks файлов по пути: {input_path}")
        return
    
    wb = openpyxl.Workbook()
    first_sheet = True
    headers = ["ID", "Character", "Original", "TL", "TLE"]
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
    
    total_rows = 0
    sheets_created = 0
    
    for filepath in files:
        filename = os.path.basename(filepath)
        sheet_title = sanitize_sheet_name(filename)
        _, blocks = parse_ks_file(filepath)
        
        # Пропускаем файлы без текста
        if not blocks:
            continue
        
        if first_sheet:
            ws = wb.active
            ws.title = sheet_title
            first_sheet = False
        else:
            ws = wb.create_sheet(title=sheet_title)
        
        sheets_created += 1
        ws.append(headers)
        
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = align_center
        
        for b in blocks:
            ws.append([
                b['block_id'],
                b['character'],
                b['text'],
                "",  # TL
                ""   # TLE
            ])
            total_rows += 1
        
        # Ширина колонок
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 16
        ws.column_dimensions['C'].width = 55
        ws.column_dimensions['D'].width = 55
        ws.column_dimensions['E'].width = 55
        
        for r in range(2, ws.max_row + 1):
            ws.cell(row=r, column=1).alignment = align_center
            ws.cell(row=r, column=2).alignment = align_center
            ws.cell(row=r, column=3).alignment = align_left
            ws.cell(row=r, column=4).alignment = align_left
            ws.cell(row=r, column=5).alignment = align_left
    
    if sheets_created == 0:
        print("Внимание: Ни в одном из файлов не найдено текстовых блоков.")
        return
    
    wb.save(output_excel)
    print(f"Экспорт завершен: сохранено {total_rows} строк на {sheets_created} листах в '{output_excel}'")

def cmd_insert(input_path: str, scenario_dir: str, output_dir: str = None):
    """
    Обратная вставка перевода из Excel (.xlsx) или Markdown (.md) в .ks файлы.
    Если input_path - папка, обрабатываются все .md файлы в ней.
    """
    if output_dir is None:
        output_dir = scenario_dir
    os.makedirs(output_dir, exist_ok=True)
    
    updated_files = 0
    total_translated_rows = 0
    
    # Определяем тип входных данных
    if os.path.isdir(input_path):
        # Папка с .md файлами
        md_files = sorted(glob.glob(os.path.join(input_path, "*.md")))
        if not md_files:
            print(f"Не найдено .md файлов в папке: {input_path}")
            return
        
        for md_file in md_files:
            filename = os.path.basename(md_file)
            # Имя .md файла должно соответствовать имени .ks файла
            ks_filename = filename.replace('.md', '.ks')
            
            print(f"\nОбработка: {filename} -> {ks_filename}")
            
            # Читаем переводы из Markdown
            file_trans = parse_md_file(md_file)
            
            if not file_trans:
                print(f"  Внимание: не найдено переводов в {filename}")
                continue
            
            total_translated_rows += len(file_trans)
            
            # Ищем соответствующий .ks файл
            src_path = os.path.join(scenario_dir, ks_filename)
            if not os.path.isfile(src_path):
                print(f"  Внимание: не найден .ks файл: {ks_filename}")
                continue
            
            # Вставляем переводы
            lines, blocks = parse_ks_file(src_path)
            
            # Сортируем с конца к началу, чтобы не сбивать строки
            blocks.sort(key=lambda b: b['start_idx'], reverse=True)
            
            for b in blocks:
                bid = b['block_id']
                if bid not in file_trans:
                    continue
                
                has_trans, target_text = file_trans[bid]
                
                if not has_trans:
                    continue
                
                target_text = normalize_for_cp932(target_text)
                wrapped_lines = wrap_text_kag(target_text, max_len=50)
                
                # Заменяем строки блока новыми строками
                lines[b['start_idx']:b['end_idx']] = wrapped_lines
            
            dst_path = os.path.join(output_dir, ks_filename)
            
            # Собираем файл строго с CRLF (\r\n)
            full_content = "\r\n".join(lines) + "\r\n"
            
            try:
                with open(dst_path, "wb") as f:
                    f.write(full_content.encode("cp932", errors="strict"))
            except UnicodeEncodeError as err:
                print(f"  Внимание: неподдерживаемый символ в {dst_path}: {err}. Сохранено с автозаменой.")
                with open(dst_path, "wb") as f:
                    f.write(full_content.encode("cp932", errors="replace"))
            
            updated_files += 1
            print(f"  ✓ Обработано {len(file_trans)} переводов")
    
    elif os.path.isfile(input_path):
        # Один файл (.xlsx или .md)
        ext = os.path.splitext(input_path)[1].lower()
        
        if ext == '.xlsx':
            # Обработка Excel файла (существующая логика)
            wb = openpyxl.load_workbook(input_path, data_only=True)
            
            for ws in wb.worksheets:
                sheet_name = ws.title
                
                # Ищем соответствующий .ks файл
                candidate_names = [sheet_name]
                if not sheet_name.lower().endswith('.ks'):
                    candidate_names.append(sheet_name + '.ks')
                
                src_path = None
                filename = None
                for cand in candidate_names:
                    p = os.path.join(scenario_dir, cand)
                    if os.path.isfile(p):
                        src_path = p
                        filename = cand
                        break
                
                if not src_path:
                    matched = glob.glob(os.path.join(scenario_dir, f"{sheet_name}*"))
                    if matched:
                        src_path = matched[0]
                        filename = os.path.basename(src_path)
                    else:
                        continue
                
                # Читаем строки из листа
                file_trans = {}
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if not row or row[0] is None:
                        continue
                    try:
                        block_id = int(row[0])
                    except (ValueError, TypeError):
                        continue
                    
                    tl = str(row[3]) if len(row) > 3 and row[3] else ""
                    tle = str(row[4]) if len(row) > 4 and row[4] else ""
                    
                    has_trans = bool(tl or tle)
                    chosen_text = tl if tl else tle
                    
                    file_trans[block_id] = (has_trans, chosen_text)
                    if has_trans:
                        total_translated_rows += 1
                
                if not file_trans:
                    continue
                
                lines, blocks = parse_ks_file(src_path)
                blocks.sort(key=lambda b: b['start_idx'], reverse=True)
                
                for b in blocks:
                    bid = b['block_id']
                    if bid not in file_trans:
                        continue
                    
                    has_trans, target_text = file_trans[bid]
                    
                    if not has_trans:
                        continue
                    
                    target_text = normalize_for_cp932(target_text)
                    wrapped_lines = wrap_text_kag(target_text, max_len=54)
                    lines[b['start_idx']:b['end_idx']] = wrapped_lines
                
                dst_path = os.path.join(output_dir, filename)
                full_content = "\r\n".join(lines) + "\r\n"
                
                try:
                    with open(dst_path, "wb") as f:
                        f.write(full_content.encode("cp932", errors="strict"))
                except UnicodeEncodeError as err:
                    print(f"Внимание: неподдерживаемый символ в {dst_path}: {err}. Сохранено с автозаменой.")
                    with open(dst_path, "wb") as f:
                        f.write(full_content.encode("cp932", errors="replace"))
                
                updated_files += 1
        
        elif ext == '.md':
            # Обработка одного Markdown файла
            filename = os.path.basename(input_path)
            ks_filename = filename.replace('.md', '.ks')
            
            print(f"Обработка: {filename} -> {ks_filename}")
            
            file_trans = parse_md_file(input_path)
            
            if not file_trans:
                print(f"Внимание: не найдено переводов в {filename}")
                return
            
            total_translated_rows += len(file_trans)
            
            src_path = os.path.join(scenario_dir, ks_filename)
            if not os.path.isfile(src_path):
                print(f"Внимание: не найден .ks файл: {ks_filename}")
                return
            
            lines, blocks = parse_ks_file(src_path)
            blocks.sort(key=lambda b: b['start_idx'], reverse=True)
            
            for b in blocks:
                bid = b['block_id']
                if bid not in file_trans:
                    continue
                
                has_trans, target_text = file_trans[bid]
                
                if not has_trans:
                    continue
                
                target_text = normalize_for_cp932(target_text)
                wrapped_lines = wrap_text_kag(target_text, max_len=54)
                lines[b['start_idx']:b['end_idx']] = wrapped_lines
            
            dst_path = os.path.join(output_dir, ks_filename)
            full_content = "\r\n".join(lines) + "\r\n"
            
            try:
                with open(dst_path, "wb") as f:
                    f.write(full_content.encode("cp932", errors="strict"))
            except UnicodeEncodeError as err:
                print(f"Внимание: неподдерживаемый символ в {dst_path}: {err}. Сохранено с автозаменой.")
                with open(dst_path, "wb") as f:
                    f.write(full_content.encode("cp932", errors="replace"))
            
            updated_files += 1
            print(f"✓ Обработано {len(file_trans)} переводов")
        
        else:
            print(f"Ошибка: неподдерживаемый формат файла: {ext}")
            return
    
    else:
        print(f"Ошибка: путь не найден: {input_path}")
        return
    
    print(f"\nУспешно обработано и сохранено {updated_files} файлов в: '{output_dir}' (всего переведенных реплик: {total_translated_rows})")

def main():
    parser = argparse.ArgumentParser(
        description="KAG Scenario Excel/Markdown Tool (Shift-JIS / CP932 compatible)"
    )
    
    subparsers = parser.add_subparsers(dest="command", required=True)
    
    # Команда extract
    p_extract = subparsers.add_parser(
        "extract", 
        help="Экспорт .ks файлов в Excel (каждый файл на отдельный лист)"
    )
    p_extract.add_argument(
        "input", 
        help="Путь к файлу .ks или папке со сценариями (например ski\\scenario)"
    )
    p_extract.add_argument(
        "output", 
        nargs="?", 
        default="scenario.xlsx", 
        help="Выходной Excel файл (по умолчанию: scenario.xlsx)"
    )
    
    # Команда insert
    p_insert = subparsers.add_parser(
        "insert", 
        help="Импорт перевода из Excel (.xlsx) или Markdown (.md) обратно в .ks файлы"
    )
    p_insert.add_argument(
        "input", 
        help="Входной Excel файл (.xlsx), Markdown файл (.md) или папка с .md файлами"
    )
    p_insert.add_argument(
        "scenario_dir", 
        help="Папка с оригинальными .ks файлами"
    )
    p_insert.add_argument(
        "output_dir", 
        nargs="?", 
        default=None, 
        help="Папка для сохранения измененных .ks файлов (по умолчанию: перезаписать в scenario_dir)"
    )
    
    args = parser.parse_args()
    
    if args.command == "extract":
        cmd_extract(args.input, args.output)
    elif args.command == "insert":
        cmd_insert(args.input, args.scenario_dir, args.output_dir)

if __name__ == "__main__":
    main()