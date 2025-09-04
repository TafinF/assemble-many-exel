import pandas as pd
from pathlib import Path

def combine_excel_files(input_folder, output_file):
    """
    Объединяет данные из всех Excel файлов в папке в один файл
    
    Args:
        input_folder (str): Путь к папке с исходными файлами
        output_file (str): Путь для сохранения результирующего файла
    """
    
    # Получаем список всех Excel файлов в папке
    excel_files = []
    for file in Path(input_folder).glob('*.xlsx'):
        excel_files.append(file)
    for file in Path(input_folder).glob('*.xls'):
        excel_files.append(file)
    
    if not excel_files:
        print("В указанной папке не найдено Excel файлов")
        return
    
    print(f"Найдено {len(excel_files)} файлов для обработки")
    
    # Создаем пустой DataFrame для результатов
    combined_data = pd.DataFrame()
    
    # Обрабатываем каждый файл
    for file_path in excel_files:
        if  '-З' in str(file_path): # если в названиии файла у класса есть буква З, то игнорируем. Если нужны только класы с З литерой впиши not
            continue
        try:
            # Читаем первый лист, колонку В
            df = pd.read_excel(file_path, sheet_name=0, usecols='B:B',header=None)
            
            # Удаляем пустые строки
            df = df.dropna(how='all')
            # Удаляем первые 2 строки
            df = df.iloc[2:]
            # Удаляем в единственном оставшемся столбце последнее слово в каждой ячейке (отчество)
            df.iloc[:, 0] = df.iloc[:, 0].str.split().str[:-1].str.join(' ')
            # Получаем название класса из имени файла
            sfname = file_path.name.split('-')
            numberClass = sfname[0][-1] if sfname[0][-2]=='_' else sfname[0][-2]+sfname[0][-1] # Если после цифры идёт подчеркивание то пишем только одну цифру, если нет, то две цифры (10 11 класс)
            className = numberClass+'-'+sfname[1][0] # собираем название класса цифры и буква
            df.insert(0, 'Новый_столбец', className) # добавляем столбец к именам заполненный названием класса
            
            # Добавляем данные в общий DataFrame, записывая ноывые данные под старые
            combined_data = pd.concat([combined_data, df], ignore_index=True,axis=0)

            print(f"Обработан файл: {file_path.name} ({len(df)} строк)")
            
        except Exception as e:
            print(f"Ошибка при обработке файла {file_path.name}: {e}")
    
    # Сохраняем результат
    if not combined_data.empty:
        combined_data.to_excel(output_file, index=False)
        print(f"\nРезультат сохранен в: {output_file}")
        print(f"Всего строк в результирующем файле: {len(combined_data)}")
    else:
        print("Не удалось обработать ни один файл")

# Пример использования
if __name__ == "__main__":
    # Укажите путь к папке с исходными файлами
    input_folder = "exel/"
    
    # Укажите путь для сохранения результата
    output_file = "объединенный_файл.xlsx"
    
    combine_excel_files(input_folder, output_file)