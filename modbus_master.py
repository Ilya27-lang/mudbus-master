#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Modbus Master - Опрос slave-устройств и запись данных в Excel
Запись данных происходит после подтверждения пользователя в терминале
Структура таблицы:
- Строка 1: Место под серийный номер
- Строка 2: Эталонные значения (400, 800, 1200, 1600, 2000)
- Строки 3-6: Каналы 1-4, по 5 измерений в каждом
"""

from modbus_tk import modbus_tcp
import modbus_tk.defines as cst
from openpyxl import Workbook
from openpyxl import load_workbook
import os
import sys

# ==================== НАСТРОЙКИ ====================

# Настройки подключения Modbus
MODBUS_HOST = "192.168.1.100"  # IP адрес slave устройства (измените на ваш)
MODBUS_PORT = 502              # Порт Modbus TCP
SLAVE_ID = 1                   # ID slave устройства
TIMEOUT = 1.0                  # Таймаут в секундах

# Количество каналов и измерений
NUM_CHANNELS = 4               # Количество каналов (1-4)
NUM_MEASUREMENTS = 5           # Количество измерений на канал

# Адреса регистров для чтения
# Для каждого измерения считывается один регистр
# Измерение 1: адрес 0, Измерение 2: адрес 1, и т.д.
START_ADDRESS = 0              # Начальный адрес регистра

# Эталонные значения для колонок
REFERENCE_VALUES = [400, 800, 1200, 1600, 2000]

# Имя файла Excel
EXCEL_FILENAME = "modbus_measurements.xlsx"

# ===================================================


def create_excel_template(filename):
    """Создает шаблон Excel файла с требуемой структурой"""
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Измерения"
    
    # Строка 1: Место под серийный номер
    ws['A1'] = "Серийный номер:"
    ws['B1'] = ""  # Место для ввода серийного номера
    
    # Объединяем ячейки для серийного номера
    ws.merge_cells('B1:E1')
    
    # Строка 2: Заголовок "Эталонное значение" и значения
    ws['A2'] = "Эталонное значение"
    
    # Строка 2: Значения 400, 800, 1200, 1600, 2000
    for col_idx, ref_val in enumerate(REFERENCE_VALUES, start=2):
        ws.cell(row=2, column=col_idx, value=ref_val)
    
    # Строки 3-6: Каналы 1-4
    for channel in range(1, NUM_CHANNELS + 1):
        ws.cell(row=channel + 2, column=1, value=f"Канал {channel}")
        # Оставляем ячейки для данных пустыми
        for col in range(2, NUM_MEASUREMENTS + 2):
            ws.cell(row=channel + 2, column=col, value="")
    
    # Настройка ширины колонок
    ws.column_dimensions['A'].width = 15
    for col in range(2, NUM_MEASUREMENTS + 2):
        ws.column_dimensions[chr(ord('B') + col - 2)].width = 12
    
    # Сохраняем файл
    wb.save(filename)
    print(f"✓ Создан шаблон файла: {filename}")
    return filename


def read_modbus_register(host, port, slave_id, address, timeout=1.0):
    """Читает один регистр из устройства Modbus"""
    try:
        # Подключение к устройству
        master = modbus_tcp.TcpMaster(host=host, port=port)
        master.set_timeout(timeout)
        
        # Чтение регистра
        result = master.execute(
            slave_id,
            cst.READ_HOLDING_REGISTERS,
            address,
            1
        )
        
        # Закрываем соединение
        master.close()
        
        if result:
            return result[0]
        else:
            return None
    
    except Exception as e:
        print(f"✗ Ошибка чтения: {e}")
        return None


def get_user_confirmation():
    """Запрашивает подтверждение у пользователя"""
    while True:
        response = input("\nЗаписать данные в Excel? (y/n): ").strip().lower()
        if response in ['y', 'yes', 'д', 'да']:
            return True
        elif response in ['n', 'no', 'н', 'нет']:
            return False
        else:
            print("Пожалуйста, введите 'y' для подтверждения или 'n' для отказа")


def write_data_to_excel(filename, channel_num, measurement_num, value):
    """Записывает значение в соответствующую ячейку Excel"""
    
    # Определяем строку (канал) и колонку (измерение)
    row = channel_num + 2  # Канал 1 = строка 3, Канал 2 = строка 4, и т.д.
    col = measurement_num + 1  # Измерение 1 = колонка B, Измерение 2 = колонка C, и т.д.
    
    try:
        # Проверяем существование файла
        if not os.path.exists(filename):
            create_excel_template(filename)
        
        # Открываем существующий файл
        wb = load_workbook(filename)
        ws = wb.active
        
        # Записываем значение
        ws.cell(row=row, column=col, value=value)
        
        # Сохраняем файл
        wb.save(filename)
        
        ref_value = REFERENCE_VALUES[measurement_num - 1]
        print(f"✓ Записано: Канал {channel_num}, Измерение {measurement_num} (эталон: {ref_value}) = {value}")
        
    except Exception as e:
        print(f"✗ Ошибка записи в файл: {e}")
        return False
    
    return True


def main():
    print("=" * 70)
    print("Modbus Master - Запись данных в Excel с подтверждением")
    print("=" * 70)
    print(f"\nНастройки:")
    print(f"  Хост: {MODBUS_HOST}:{MODBUS_PORT}")
    print(f"  ID устройства: {SLAVE_ID}")
    print(f"  Каналов: {NUM_CHANNELS}")
    print(f"  Измерений на канал: {NUM_MEASUREMENTS}")
    print(f"  Начальный адрес регистра: {START_ADDRESS}")
    print(f"  Файл: {EXCEL_FILENAME}")
    print("=" * 70)
    
    # Создаем шаблон Excel если файл не существует
    if not os.path.exists(EXCEL_FILENAME):
        create_excel_template(EXCEL_FILENAME)
        print("\nОткройте файл и введите серийный номер в ячейке B1 перед началом работы")
        input("\nНажмите Enter для продолжения...")
    
    # Основной цикл опроса
    total_writes = 0
    
    try:
        for channel in range(1, NUM_CHANNELS + 1):
            print(f"\n{'=' * 70}")
            print(f"КАНАЛ {channel}")
            print(f"{'=' * 70}")
            
            for measurement in range(1, NUM_MEASUREMENTS + 1):
                ref_value = REFERENCE_VALUES[measurement - 1]
                
                # Вычисляем адрес регистра для текущего измерения
                # Адреса идут последовательно: 0, 1, 2, 3, 4 для каждого канала
                address = START_ADDRESS + (measurement - 1)
                
                print(f"\n→ Измерение {measurement}: эталонное значение = {ref_value}")
                print(f"  Чтение регистра по адресу {address}...")
                
                # Читаем данные из Modbus
                value = read_modbus_register(MODBUS_HOST, MODBUS_PORT, SLAVE_ID, address, TIMEOUT)
                
                if value is None:
                    print("  ✗ Не удалось прочитать данные")
                    print("  Проверьте подключение и настройки устройства")
                    # Спрашиваем продолжать ли
                    cont = input("  Продолжить следующее измерение? (y/n): ").strip().lower()
                    if cont in ['n', 'no', 'н', 'нет']:
                        print("Работа прервана пользователем")
                        return
                    continue
                
                print(f"  Получено значение: {value}")
                
                # Запрашиваем подтверждение у пользователя
                if get_user_confirmation():
                    # Записываем данные в Excel
                    if write_data_to_excel(EXCEL_FILENAME, channel, measurement, value):
                        total_writes += 1
                    else:
                        print("  ✗ Ошибка записи данных")
                else:
                    print("  ⊘ Запись отменена пользователем")
                
                # Пауза перед следующим измерением (если это не последнее)
                if measurement < NUM_MEASUREMENTS or channel < NUM_CHANNELS:
                    print("\n  --- Готов к следующему измерению ---")
        
        # Завершение работы
        print(f"\n{'=' * 70}")
        print("РАБОТА ЗАВЕРШЕНА")
        print(f"{'=' * 70}")
        print(f"Всего записей выполнено: {total_writes}")
        print(f"Данные сохранены в файле: {EXCEL_FILENAME}")
        print(f"\nПроверьте файл и заполните серийный номер в ячейке B1 если еще не сделали этого")
        
    except KeyboardInterrupt:
        print("\n\n⚠ Работа прервана пользователем")
        print(f"Выполнено записей: {total_writes}")
    
    except Exception as e:
        print(f"\n✗ Критическая ошибка: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
