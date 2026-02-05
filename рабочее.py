import openpyxl
import tkinter as tk
from tkinter import messagebox, filedialog, simpledialog, Toplevel
from tkinter import ttk
import os
from datetime import datetime
import shutil
import re
import pandas as pd
from openpyxl.utils import get_column_letter
import numpy as np

class TemplateAnalyzer:
    """АНАЛИЗАТОР СТРУКТУРЫ ШАБЛОНА"""
    
    def __init__(self):
        self.metrics = {
            'Коэффициент своевременности выполнения': 'timeliness_coef',
            'Коэффициент неравномерности нагрузки': 'unevenness_coef',
            'Прогнозируемая нагрузка': 'predicted_load',
            'Индекс эффективности обработки': 'efficiency_index',
            'Сравнительный индекс качества': 'quality_index'
        }
        
        self.months_ru = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
                         'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']

    def analyze_template(self, template_path):
        """Анализирует структуру шаблона"""
        print("DEBUG: Анализ структуры шаблона...")
        
        try:
            wb = openpyxl.load_workbook(template_path)
            structure = {
                'general_report': self._analyze_general_report(wb),
                'branches_report': self._analyze_branches_report(wb)
            }
            return structure
        except Exception as e:
            print(f"DEBUG: Ошибка анализа шаблона: {e}")
            return None

    def _analyze_general_report(self, wb):
        """Анализирует структуру общего отчета"""
        if 'отчет общий' not in wb.sheetnames:
            return None
            
        ws = wb['отчет общий']
        structure = {
            'sheet_name': 'отчет общий',
            'periods': {},
            'metrics_positions': {}
        }
        
        # Находим метрики
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=row, column=col).value
                if cell_value:
                    cell_str = str(cell_value).strip()
                    
                    # Ищем метрики
                    for metric_ru, metric_en in self.metrics.items():
                        if metric_ru.lower() in cell_str.lower():
                            structure['metrics_positions'][metric_en] = {
                                'row': row,
                                'col': col,
                                'address': f"{get_column_letter(col)}{row}"
                            }
                            print(f"DEBUG: Найдена метрика {metric_ru} в {get_column_letter(col)}{row}")
        
        # Находим периоды
        current_period = None
        for row in range(1, min(50, ws.max_row + 1)):
            for col in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=row, column=col).value
                if cell_value:
                    cell_str = str(cell_value).strip()
                    
                    # Ищем месяцы
                    for month in self.months_ru:
                        if month.lower() in cell_str.lower():
                            if current_period not in structure['periods']:
                                structure['periods'][current_period] = {}
                            structure['periods'][current_period][month] = col
                            print(f"DEBUG: Найден месяц {month} в колонке {col}")
                    
                    # Ищем кварталы и полугодия
                    if 'квартал' in cell_str.lower() or 'полугодие' in cell_str.lower() or 'год' in cell_str.lower():
                        current_period = cell_str
                        structure['periods'][current_period] = {'col': col}
                        print(f"DEBUG: Найден период {current_period} в колонке {col}")
        
        return structure

    def _analyze_branches_report(self, wb):
        """Анализирует структуру отчета по филиалам с учетом блочной структуры"""
        if 'отчет по филиалам' not in wb.sheetnames:
            return None
            
        ws = wb['отчет по филиалам']
        structure = {
            'sheet_name': 'отчет по филиалам',
            'blocks': {},  # Будем хранить информацию о блоках
            'branches': {},
            'metrics_columns': {}
        }
        
        # Определяем блоки по заголовкам
        blocks = []
        current_block = None
        
        for row in range(1, ws.max_row + 1):
            cell_value = ws.cell(row=row, column=1).value
            if cell_value:
                cell_str = str(cell_value).strip()
                
                # Ищем начало нового блока (ЯНВАРЬ, АПРЕЛЬ, ИЮЛЬ, ОКТЯБРЬ)
                if any(month in cell_str.upper() for month in ['ЯНВАРЬ', 'АПРЕЛЬ', 'ИЮЛЬ', 'ОКТЯБРЬ']):
                    if current_block:
                        blocks.append(current_block)
                    current_block = {
                        'name': cell_str,
                        'start_row': row,
                        'months': [],
                        'periods': {}
                    }
                # Ищем месяцы внутри блока
                elif current_block and any(month in cell_str.upper() for month in 
                                         ['ФЕВРАЛЬ', 'МАРТ', 'МАЙ', 'ИЮНЬ', 'АВГУСТ', 'СЕНТЯБРЬ', 'НОЯБРЬ', 'ДЕКАБРЬ']):
                    current_block['months'].append({
                        'name': cell_str,
                        'row': row
                    })
                # Ищем итоговые периоды (кварталы, полугодия)
                elif current_block and any(period in cell_str.upper() for period in 
                                         ['ИТОГО', 'ПОЛУГОДИЕ', 'КВАРТАЛ', 'ГОД']):
                    current_block['periods'][cell_str] = row
        
        if current_block:
            blocks.append(current_block)
        
        structure['blocks'] = blocks
        return structure

class UniversalExcelAnalyzer:
    """
    УНИВЕРСАЛЬНЫЙ АНАЛИЗАТОР СТРУКТУРЫ EXCEL ФАЙЛОВ
    """
    
    def __init__(self):
        self.target_metrics = {
            'Коэффициент своевременности выполнения': 'timeliness_coef',
            'Коэффициент неравномерности нагрузки': 'unevenness_coef', 
            'Прогнозируемая нагрузка': 'predicted_load',
            'Индекс эффективности обработки': 'efficiency_index',
            'Сравнительный индекс качества': 'quality_index'
        }
        
        self.month_translation = {
            'январь': 'Январь', 'февраль': 'Февраль', 'март': 'Март',
            'апрель': 'Апрель', 'май': 'Май', 'июнь': 'Июнь',
            'июль': 'Июль', 'август': 'Август', 'сентябрь': 'Сентябрь',
            'октябрь': 'Октябрь', 'ноябрь': 'Ноябрь', 'декабрь': 'Декабрь'
        }

    def analyze_excel_file(self, file_path, sheet_name=None):
        """
        Основная функция анализа Excel файла
        """
        print(f"DEBUG: Анализ файла: {file_path}")
        
        if not os.path.exists(file_path):
            messagebox.showerror("Ошибка", f"Файл не найден: {file_path}")
            return None
        
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            
            if not sheet_name:
                sheet_name = wb.sheetnames[0]
            
            ws = wb[sheet_name]
            
            print(f"DEBUG: Лист: {sheet_name}, строк: {ws.max_row}, столбцов: {ws.max_column}")
            
            structure = self._analyze_branches_report(ws, sheet_name)
            
            return structure
                
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при чтении файла: {str(e)}")
            return None

    def _analyze_branches_report(self, worksheet, sheet_name):
        """
        Анализ отчета по филиалам
        """
        print("DEBUG: Анализ отчета по филиалам...")
        
        structure = {
            'sheet_name': sheet_name,
            'report_type': 'branches',
            'year': None,
            'branches': {},
            'data_positions': {},
            'raw_data': {}
        }
        
        self._extract_all_data(worksheet, structure)
        
        return structure

    def _extract_all_data(self, worksheet, structure):
        """Извлекает все данные из файла ИД"""
        print("DEBUG: Извлечение всех данных из ИД...")
        
        # Определяем структуру блоков данных
        data_blocks = [
            {'name': '1 квартал', 'start_row': 4, 'months': ['Январь', 'Февраль', 'Март']},
            {'name': '2 квартал', 'start_row': 18, 'months': ['Апрель', 'Май', 'Июнь']},
            {'name': '3 квартал', 'start_row': 32, 'months': ['Июль', 'Август', 'Сентябрь']},
            {'name': '4 квартал', 'start_row': 46, 'months': ['Октябрь', 'Ноябрь', 'Декабрь']}
        ]
        
        # Список филиалов
        branches = [
            'Аппарат управления', 'Березниковские ЭС', 'Кунгурские ЭС',
            'Очерские ЭС', 'Пермские городские ЭС', 'Северные ЭС',
            'Центральные ЭС', 'Чайковские ЭС', 'Чусовские ЭС'
        ]
        
        structure['raw_data'] = {}
        
        for branch_idx, branch_name in enumerate(branches):
            structure['raw_data'][branch_name] = {'months': {}}
            
            for block in data_blocks:
                row_num = block['start_row'] + branch_idx
                
                for month_idx, month_name in enumerate(block['months']):
                    # Каждый месяц занимает 4 столбца
                    base_col = 2 + month_idx * 4  # B, F, J и т.д.
                    
                    try:
                        поступило = worksheet.cell(row=row_num, column=base_col).value
                        выполнено = worksheet.cell(row=row_num, column=base_col + 1).value
                        нарушения = worksheet.cell(row=row_num, column=base_col + 2).value
                        
                        # Преобразуем в числа
                        поступило = self._safe_float_convert(поступило)
                        выполнено = self._safe_float_convert(выполнено)
                        нарушения = self._safe_float_convert(нарушения)
                        
                        if поступило is not None or выполнено is not None:
                            structure['raw_data'][branch_name]['months'][month_name] = {
                                'поступило': поступило or 0,
                                'выполнено': выполнено or 0,
                                'нарушения': нарушения or 0
                            }
                            print(f"DEBUG: {branch_name} {month_name}: поступило={поступило}, выполнено={выполнено}, нарушения={нарушения}")
                            
                    except Exception as e:
                        print(f"DEBUG: Ошибка извлечения данных для {branch_name} {month_name}: {e}")
        
        print(f"DEBUG: Извлечены данные для {len(structure['raw_data'])} филиалов")

    def _safe_float_convert(self, value):
        """Безопасное преобразование в float"""
        if value is None or value == "":
            return None
        try:
            return float(value)
        except (ValueError, TypeError):
            return None

class DataCalculator:
    """КЛАСС ДЛЯ РАСЧЕТА ВСЕХ ДАННЫХ"""
    
    def __init__(self, filepath):
        self.filepath = filepath
        try:
            self.wb = openpyxl.load_workbook(filepath, data_only=True)
            self.ws = self.wb.active
            self.analyzer = UniversalExcelAnalyzer()
            self.structure = None
            print(f"DEBUG: Файл загружен, лист: {self.ws.title}")
        except Exception as e:
            raise Exception(f"Ошибка загрузки файла: {e}")
    
    def analyze_data_file(self):
        """Анализирует структуру файла с данными"""
        print("DEBUG: Начинаем анализ структуры файла...")
        self.structure = self.analyzer.analyze_excel_file(self.filepath)
        
        if self.structure:
            print(f"DEBUG: Тип отчета: {self.structure['report_type']}")
            print(f"DEBUG: Сырые данные: {len(self.structure.get('raw_data', {}))}")
        else:
            print("DEBUG: Структура не определена!")
            
        return self.structure
    
    def calculate_all_data(self):
        """ВЫСЧИТЫВАЕТ ВСЕ ДАННЫЕ ДЛЯ ВСЕХ ПЕРИОДОВ И ФИЛИАЛОВ"""
        
        if not self.structure:
            self.analyze_data_file()
        
        all_data = {
            'general': self.calculate_general_data(),
            'branches': self.calculate_branches_data()
        }
        
        return all_data

    def calculate_general_data(self):
        """РАСЧЕТ ОБЩИХ ДАННЫХ ПО ВСЕМ ФИЛИАЛАМ"""
        print("DEBUG: Расчет общих данных...")
        
        general_data = {
            'months': {},
            'quarters': {},
            'half_years': {},
            'year': {}
        }
        
        if not self.structure or 'raw_data' not in self.structure:
            return general_data
        
        # Агрегируем данные по всем филиалам
        months_data = {}
        monthly_loads = {}  # Для расчета неравномерности
        
        for branch_name, branch_data in self.structure['raw_data'].items():
            for month_name, month_data in branch_data['months'].items():
                if month_name not in months_data:
                    months_data[month_name] = {
                        'поступило': 0,
                        'выполнено': 0,
                        'нарушения': 0
                    }
                    monthly_loads[month_name] = []
                
                months_data[month_name]['поступило'] += month_data.get('поступило', 0)
                months_data[month_name]['выполнено'] += month_data.get('выполнено', 0)
                months_data[month_name]['нарушения'] += month_data.get('нарушения', 0)
                monthly_loads[month_name].append(month_data.get('поступило', 0))
        
        # Рассчитываем метрики для каждого месяца
        for month_name, data in months_data.items():
            general_data['months'][month_name] = self._calculate_metrics(data, monthly_loads[month_name])
        
        # Рассчитываем кварталы
        quarters = {
            1: ['Январь', 'Февраль', 'Март'],
            2: ['Апрель', 'Май', 'Июнь'],
            3: ['Июль', 'Август', 'Сентябрь'],
            4: ['Октябрь', 'Ноябрь', 'Декабрь']
        }
        
        for quarter_num, quarter_months in quarters.items():
            quarter_data = self._calculate_period_data(general_data['months'], quarter_months)
            if quarter_data:
                general_data['quarters'][quarter_num] = quarter_data
        
        # Рассчитываем полугодия
        half_years = {
            1: ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь'],
            2: ['Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
        }
        
        for half_year_num, half_year_months in half_years.items():
            half_year_data = self._calculate_period_data(general_data['months'], half_year_months)
            if half_year_data:
                general_data['half_years'][half_year_num] = half_year_data
        
        # Рассчитываем годовые данные
        all_months = list(months_data.keys())
        year_data = self._calculate_period_data(general_data['months'], all_months)
        if year_data:
            general_data['year'] = year_data
        
        return general_data

    def calculate_branches_data(self):
        """РАСЧЕТ ДАННЫХ ДЛЯ ВСЕХ ФИЛИАЛОВ"""
        print("DEBUG: Расчет данных по филиалам...")
        
        branches_data = {}
        
        if not self.structure or 'raw_data' not in self.structure:
            return branches_data
        
        # Собираем все нагрузки по месяцам для расчета неравномерности
        all_monthly_loads = {}
        for branch_name, branch_data in self.structure['raw_data'].items():
            for month_name, month_data in branch_data['months'].items():
                if month_name not in all_monthly_loads:
                    all_monthly_loads[month_name] = []
                all_monthly_loads[month_name].append(month_data.get('поступило', 0))
        
        for branch_name, branch_raw_data in self.structure['raw_data'].items():
            branch_data = {
                'months': {},
                'quarters': {},
                'half_years': {},
                'year': {}
            }
            
            # Рассчитываем данные по месяцам
            for month_name, month_raw_data in branch_raw_data['months'].items():
                # Для неравномерности используем данные всех филиалов за этот месяц
                branch_loads = all_monthly_loads.get(month_name, [])
                branch_data['months'][month_name] = self._calculate_metrics(month_raw_data, branch_loads)
            
            # Рассчитываем кварталы
            quarters = {
                1: ['Январь', 'Февраль', 'Март'],
                2: ['Апрель', 'Май', 'Июнь'],
                3: ['Июль', 'Август', 'Сентябрь'],
                4: ['Октябрь', 'Ноябрь', 'Декабрь']
            }
            
            for quarter_num, quarter_months in quarters.items():
                quarter_data = self._calculate_period_data(branch_data['months'], quarter_months)
                if quarter_data:
                    branch_data['quarters'][quarter_num] = quarter_data
            
            # Рассчитываем полугодия
            half_years = {
                1: ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь'],
                2: ['Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
            }
            
            for half_year_num, half_year_months in half_years.items():
                half_year_data = self._calculate_period_data(branch_data['months'], half_year_months)
                if half_year_data:
                    branch_data['half_years'][half_year_num] = half_year_data
            
            # Рассчитываем годовые данные
            all_months = list(branch_raw_data['months'].keys())
            year_data = self._calculate_period_data(branch_data['months'], all_months)
            if year_data:
                branch_data['year'] = year_data
            
            branches_data[branch_name] = branch_data
        
        return branches_data

    def _calculate_metrics(self, data, all_loads=None):
        """РАСЧЕТ МЕТРИК НА ОСНОВЕ ДАННЫХ"""
        поступило = data.get('поступило', 0)
        выполнено = data.get('выполнено', 0)
        нарушения = data.get('нарушения', 0)
        
        # Коэффициент своевременности выполнения
        if выполнено > 0:
            timeliness_coef = ((выполнено - нарушения) / выполнено) * 100
        else:
            timeliness_coef = 0
        
        # Коэффициент неравномерности нагрузки
        unevenness_coef = self._calculate_unevenness_coef(all_loads) if all_loads else 0
        
        # Прогнозируемая нагрузка
        predicted_load = поступило
        
        # Индекс эффективности обработки
        if поступило > 0 and выполнено > 0:
            efficiency_index = (выполнено / поступило) * (1 - (нарушения / выполнено))
        else:
            efficiency_index = 0
        
        # Сравнительный индекс качества
        if выполнено > 0:
            quality_index = (выполнено - нарушения) / выполнено
        else:
            quality_index = 0
        
        return {
            'timeliness_coef': round(timeliness_coef, 2),
            'unevenness_coef': round(unevenness_coef, 2),
            'predicted_load': round(predicted_load, 2),
            'efficiency_index': round(efficiency_index, 4),
            'quality_index': round(quality_index, 4)
        }

    def _calculate_unevenness_coef(self, loads):
        """РАСЧЕТ КОЭФФИЦИЕНТА НЕРАВНОМЕРНОСТИ НАГРУЗКИ"""
        if not loads or len(loads) < 2:
            return 0
        
        valid_loads = [load for load in loads if load > 0]
        if len(valid_loads) < 2:
            return 0
        
        # Коэффициент вариации (стандартное отклонение / среднее значение)
        mean_load = np.mean(valid_loads)
        std_load = np.std(valid_loads)
        
        if mean_load > 0:
            coefficient_of_variation = (std_load / mean_load) * 100
            return round(coefficient_of_variation, 2)
        else:
            return 0

    def _calculate_period_data(self, months_data, period_months):
        """РАСЧЕТ ДАННЫХ ЗА ПЕРИОД"""
        available_data = []
        total_load = 0
        
        for month in period_months:
            if month in months_data:
                month_data = months_data[month]
                available_data.append(month_data)
                total_load += month_data.get('predicted_load', 0)
        
        if not available_data:
            return None
        
        # Усредняем коэффициенты
        result = {}
        metrics_to_avg = ['timeliness_coef', 'unevenness_coef', 'efficiency_index', 'quality_index']
        
        for metric in metrics_to_avg:
            values = [data.get(metric, 0) for data in available_data if data.get(metric, 0) > 0]
            if values:
                result[metric] = sum(values) / len(values)
            else:
                result[metric] = 0
        
        # Суммируем нагрузку
        result['predicted_load'] = total_load
        
        # Округляем
        for key in result:
            if key in ['timeliness_coef', 'unevenness_coef', 'predicted_load']:
                result[key] = round(result[key], 2)
            else:
                result[key] = round(result[key], 4)
        
        return result

class ExcelReportApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Отчёт годовой расчёты")
        self.root.geometry("600x400")

        self.style = ttk.Style()
        self.style.configure("TButton", padding=6, relief="flat", background="#e1e1e1", foreground="black", font=('Calibri', 10, 'bold'))
        self.style.map("TButton", background=[("active", "#d1d1d1")], foreground=[("active", "black")])
        self.style.configure("TLabel", padding=6, background="#f0f0f0", font=('Calibri', 10))

        self.filepath = None
        self.data_calculator = None
        self.template_path = None
        self.template_analyzer = TemplateAnalyzer()
        self.template_structure = None
        self.create_widgets()

    def create_widgets(self):
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)

        self.select_button = ttk.Button(main_frame, text="Выбрать файл Excel", command=self.select_file)
        self.select_button.pack(pady=10, fill=tk.X)

        self.select_template_button = ttk.Button(main_frame, text="Выбрать шаблон отчета", command=self.select_template)
        self.select_template_button.pack(pady=10, fill=tk.X)

        self.generate_report_button = ttk.Button(main_frame, text="Создать отчет по шаблону", command=self.generate_report, state="disabled")
        self.generate_report_button.pack(pady=10, fill=tk.X)

        self.status_label = ttk.Label(main_frame, text="Файл не выбран", foreground="gray")
        self.status_label.pack(pady=10, fill=tk.X)

        self.template_status_label = ttk.Label(main_frame, text="Шаблон не выбран", foreground="gray")
        self.template_status_label.pack(pady=10, fill=tk.X)

        self.progress = ttk.Progressbar(main_frame, mode='indeterminate', length=400)
        self.progress.pack(pady=10, fill=tk.X)

    def select_file(self):
        filepath = filedialog.askopenfilename(
            title="Выберите файл Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )

        if filepath:
            self.filepath = filepath
            self.data_calculator = DataCalculator(filepath)
            filename = filepath.split('/')[-1]
            self.status_label.config(text=f"Выбран файл: {filename}", foreground="green")
            if self.template_path:
                self.generate_report_button.config(state="normal")
            messagebox.showinfo("Файл выбран", f"Файл {filename} успешно выбран!")

    def select_template(self):
        template_path = filedialog.askopenfilename(
            title="Выберите шаблон отчета",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )

        if template_path:
            self.template_path = template_path
            filename = template_path.split('/')[-1]
            self.template_status_label.config(text=f"Выбран шаблон: {filename}", foreground="green")
            
            # Анализируем структуру шаблона
            self.template_structure = self.template_analyzer.analyze_template(template_path)
            
            if self.filepath:
                self.generate_report_button.config(state="normal")
            messagebox.showinfo("Шаблон выбран", f"Шаблон {filename} успешно выбран!")

    def generate_report(self):
        if not self.filepath or not self.template_path:
            messagebox.showwarning("Ошибка", "Сначала выберите файл данных и шаблон!")
            return

        try:
            self.progress.start()
            self.generate_report_button.config(state="disabled")
            self.root.update()

            # АНАЛИЗИРУЕМ ДАННЫЕ
            print("=== АНАЛИЗ ДАННЫХ ===")
            self.data_calculator.analyze_data_file()
            
            print("=== РАСЧЕТ ДАННЫХ ===")
            all_data = self.data_calculator.calculate_all_data()

            current_year = datetime.now().year
            output_filename = f"Отчет_{current_year}.xlsx"
            output_path = filedialog.asksaveasfilename(
                title="Сохранить отчет как",
                defaultextension=".xlsx",
                initialfile=output_filename,
                filetypes=[("Excel files", "*.xlsx")]
            )

            if not output_path:
                return

            # Копируем шаблон
            shutil.copy2(self.template_path, output_path)

            # Загружаем созданный файл для заполнения
            wb = openpyxl.load_workbook(output_path)
            
            # ЗАПОЛНЯЕМ ОТЧЕТЫ ВСЕМИ ДАННЫМИ
            self.fill_all_reports_with_data(wb, all_data)

            # Сохраняем изменения
            wb.save(output_path)

            messagebox.showinfo("Успех", f"Отчет успешно создан и сохранен как:\n{output_path}")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Произошла ошибка при создании отчета: {str(e)}")
        finally:
            self.progress.stop()
            self.generate_report_button.config(state="normal")

    def fill_all_reports_with_data(self, wb, all_data):
        """ЗАПОЛНЯЕТ ВСЕ ОТЧЕТЫ ВСЕМИ РАССЧИТАННЫМИ ДАННЫМИ"""
        
        print("DEBUG: Начинаем заполнение отчетов данными...")
        
        if not self.template_structure:
            print("DEBUG: Структура шаблона не определена!")
            return
        
        # Заполняем общий отчет
        if 'general_report' in self.template_structure and self.template_structure['general_report']:
            print("DEBUG: Заполняем общий отчет")
            self.fill_general_report_with_data(wb, all_data['general'])
        
        # Заполняем отчет по филиалам
        if 'branches_report' in self.template_structure and self.template_structure['branches_report']:
            print("DEBUG: Заполняем отчет по филиалам")
            self.fill_branches_report_with_data(wb, all_data['branches'])

    def fill_general_report_with_data(self, wb, general_data):
        """ЗАПОЛНЯЕТ ОБЩИЙ ОТЧЕТ ДАННЫМИ"""
        print("DEBUG: Заполнение общего отчета...")
        
        general_structure = self.template_structure['general_report']
        ws = wb[general_structure['sheet_name']]
        
        # Простая логика заполнения - ищем заголовки месяцев и заполняем данные под ними
        months_order = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
                       'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
        
        # Находим все месяцы в шаблоне
        month_positions = {}
        for row in range(1, min(20, ws.max_row + 1)):
            for col in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=row, column=col).value
                if cell_value:
                    cell_str = str(cell_value).strip()
                    for month in months_order:
                        if month.lower() in cell_str.lower():
                            month_positions[month] = {'row': row, 'col': col}
                            print(f"DEBUG: Найден месяц {month} в {get_column_letter(col)}{row}")
        
        # Заполняем данные для найденных месяцев
        for month, position in month_positions.items():
            if month in general_data['months']:
                month_data = general_data['months'][month]
                self._fill_metrics_under_header(ws, position['row'], position['col'], month_data)
        
        # Заполняем кварталы
        self._fill_quarter_data(ws, general_data, months_order)
        
        # Заполняем полугодия и год
        self._fill_period_data(ws, general_data)

    def _fill_metrics_under_header(self, ws, header_row, header_col, data):
        """Заполняет метрики под заголовком"""
        metrics_order = ['timeliness_coef', 'unevenness_coef', 'predicted_load', 
                        'efficiency_index', 'quality_index']
        
        for i, metric in enumerate(metrics_order):
            if metric in data:
                value = data[metric]
                if value != 0:
                    ws.cell(row=header_row + 1 + i, column=header_col).value = value
                    print(f"DEBUG: Записано {metric}={value} в {get_column_letter(header_col)}{header_row + 1 + i}")

    def _fill_quarter_data(self, ws, general_data, months_order):
        """Заполняет данные по кварталам"""
        quarters = {
            '1 квартал': ['Январь', 'Февраль', 'Март'],
            '2 квартал': ['Апрель', 'Май', 'Июнь'], 
            '3 квартал': ['Июль', 'Август', 'Сентябрь'],
            '4 квартал': ['Октябрь', 'Ноябрь', 'Декабрь']
        }
        
        # Ищем заголовки кварталов
        for row in range(1, min(50, ws.max_row + 1)):
            for col in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=row, column=col).value
                if cell_value:
                    cell_str = str(cell_value).strip()
                    for quarter_name, quarter_months in quarters.items():
                        if quarter_name.lower() in cell_str.lower():
                            quarter_num = list(quarters.keys()).index(quarter_name) + 1
                            if quarter_num in general_data['quarters']:
                                quarter_data = general_data['quarters'][quarter_num]
                                self._fill_metrics_under_header(ws, row, col, quarter_data)
                                print(f"DEBUG: Заполнен {quarter_name} в {get_column_letter(col)}{row}")

    def _fill_period_data(self, ws, general_data):
        """Заполняет данные по полугодиям и году"""
        periods = {
            '1 полугодие': ('half_years', 1),
            '2 полугодие': ('half_years', 2), 
            'год': ('year', 'year')
        }
        
        for row in range(1, min(50, ws.max_row + 1)):
            for col in range(1, ws.max_column + 1):
                cell_value = ws.cell(row=row, column=col).value
                if cell_value:
                    cell_str = str(cell_value).strip()
                    for period_name, (data_type, period_key) in periods.items():
                        if period_name.lower() in cell_str.lower():
                            if data_type == 'year' and general_data.get('year'):
                                period_data = general_data['year']
                            elif data_type in general_data and period_key in general_data[data_type]:
                                period_data = general_data[data_type][period_key]
                            else:
                                continue
                            
                            self._fill_metrics_under_header(ws, row, col, period_data)

    def fill_branches_report_with_data(self, wb, branches_data):
        """ЗАПОЛНЯЕТ ОТЧЕТ ПО ФИЛИАЛАМ ДАННЫМИ"""
        print("DEBUG: Заполнение отчета по филиалам...")
        
        # Получаем лист для отчета по филиалам
        branches_structure = self.template_structure['branches_report']
        ws = wb[branches_structure['sheet_name']]
        
        # Структура метрик
        metrics = {
            'Коэффициент своевременности выполнения': 'timeliness_coef',
            'Коэффициент неравномерности нагрузки': 'unevenness_coef',
            'Прогнозируемая нагрузка': 'predicted_load',
            'Индекс эффективности обработки': 'efficiency_index',
            'Сравнительный индекс качества': 'quality_index'
        }
        
        # Сопоставление филиалов
        branch_mapping = {
            'Аппарат управления': 4,
            'Березниковские ЭС': 5,
            'Кунгурские ЭС': 6,
            'Очерские ЭС': 7,
            'Пермские городские ЭС': 8,
            'Северные ЭС': 9,
            'Центральные ЭС': 10,
            'Чайковские ЭС': 11,
            'Чусовские ЭС': 12
        }
        
        # Правильная структура периодов
        periods = [
            {'name': '1 квартал', 'months': ['Январь', 'Февраль', 'Март'], 
             'month_cols': [2, 7, 12], 'quarter_col': 17},
            {'name': '2 квартал', 'months': ['Апрель', 'Май', 'Июнь'], 
             'month_cols': [22, 27, 32], 'quarter_col': 37},
            {'name': '3 квартал', 'months': ['Июль', 'Август', 'Сентябрь'], 
             'month_cols': [42, 47, 52], 'quarter_col': 57},
            {'name': '4 квартал', 'months': ['Октябрь', 'Ноябрь', 'Декабрь'], 
             'month_cols': [62, 67, 72], 'quarter_col': 77}
        ]
        
        # Заполняем данные для каждого филиала
        for branch_name, branch_data in branches_data.items():
            if branch_name in branch_mapping:
                row_num = branch_mapping[branch_name]
                
                print(f"DEBUG: Заполняем данные для {branch_name} в строке {row_num}")
                
                # Заполняем данные по периодам
                for period in periods:
                    # Заполняем месяцы
                    for month_idx, month_name in enumerate(period['months']):
                        if month_name in branch_data['months']:
                            month_data = branch_data['months'][month_name]
                            start_col = period['month_cols'][month_idx]
                            self._fill_branch_metrics(ws, row_num, start_col, metrics, month_data)
                            print(f"DEBUG: {branch_name} {month_name} -> колонка {start_col}")
                    
                    # Заполняем квартал
                    quarter_num = periods.index(period) + 1
                    if quarter_num in branch_data['quarters']:
                        quarter_data = branch_data['quarters'][quarter_num]
                        self._fill_branch_metrics(ws, row_num, period['quarter_col'], metrics, quarter_data)
                        print(f"DEBUG: {branch_name} квартал {quarter_num} -> колонка {period['quarter_col']}")
                
                # Заполняем полугодия и год
                half_year_cols = [82, 87]  # Столбцы для полугодий
                year_col = 92  # Столбец для года
                
                # Первое полугодие
                if 1 in branch_data['half_years']:
                    half_year_data = branch_data['half_years'][1]
                    self._fill_branch_metrics(ws, row_num, half_year_cols[0], metrics, half_year_data)
                    print(f"DEBUG: {branch_name} 1 полугодие -> колонка {half_year_cols[0]}")
                
                # Второе полугодие
                if 2 in branch_data['half_years']:
                    half_year_data = branch_data['half_years'][2]
                    self._fill_branch_metrics(ws, row_num, half_year_cols[1], metrics, half_year_data)
                    print(f"DEBUG: {branch_name} 2 полугодие -> колонка {half_year_cols[1]}")
                
                # Год
                if branch_data['year']:
                    year_data = branch_data['year']
                    self._fill_branch_metrics(ws, row_num, year_col, metrics, year_data)
                    print(f"DEBUG: {branch_name} год -> колонка {year_col}")

    def _fill_branch_months_data(self, ws, row_num, branch_data, branches_structure):
        """Заполняет данные по месяцам для филиала"""
        months_order = ['Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
                       'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь']
        
        # Находим столбцы месяцев
        month_columns = {}
        for col in range(1, ws.max_column + 1):
            cell_value = ws.cell(row=1, column=col).value  # Предполагаем, что заголовки в первой строке
            if cell_value:
                cell_str = str(cell_value).strip()
                for month in months_order:
                    if month.lower() in cell_str.lower():
                        month_columns[month] = col
                        print(f"DEBUG: Найден месяц {month} в колонке {col}")
        
        # Заполняем данные
        for month, col in month_columns.items():
            if month in branch_data['months']:
                month_data = branch_data['months'][month]
                self._fill_branch_metrics_row(ws, row_num, col, month_data)

    def _fill_branch_periods_data(self, ws, row_num, branch_data):
        """Заполняет данные по периодам для филиала"""
        periods = {
            '1 квартал': ('quarters', 1),
            '2 квартал': ('quarters', 2),
            '3 квартал': ('quarters', 3), 
            '4 квартал': ('quarters', 4),
            '1 полугодие': ('half_years', 1),
            '2 полугодие': ('half_years', 2),
            'год': ('year', 'year')
        }
        
        # Находим столбцы периодов
        period_columns = {}
        for col in range(1, ws.max_column + 1):
            cell_value = ws.cell(row=1, column=col).value
            if cell_value:
                cell_str = str(cell_value).strip()
                for period_name, (data_key, period_key) in periods.items():
                    if period_name.lower() in cell_str.lower():
                        period_columns[(data_key, period_key)] = col
                        print(f"DEBUG: Найден период {period_name} в колонке {col}")
        
        # Заполняем данные
        for (data_key, period_key), col in period_columns.items():
            if data_key == 'year' and branch_data.get('year'):
                period_data = branch_data['year']
            elif data_key in branch_data and period_key in branch_data[data_key]:
                period_data = branch_data[data_key][period_key]
            else:
                continue
                
            self._fill_branch_metrics_row(ws, row_num, col, period_data)

    def _fill_metrics_row(self, ws, start_row, start_col, metrics, data):
        """Заполняет строку с метриками"""
        for metric_idx, (metric_name, metric_key) in enumerate(metrics.items()):
            if metric_key in data:
                value = data[metric_key]
                ws.cell(row=start_row + metric_idx, column=start_col).value = value
                print(f"DEBUG: Записано {metric_key}={value} в {get_column_letter(start_col)}{start_row + metric_idx}")

    def _fill_branch_metrics(self, ws, row, start_col, metrics, data):
        """Заполняет метрики для филиала"""
        for metric_idx, (metric_name, metric_key) in enumerate(metrics.items()):
            if metric_key in data:
                value = data[metric_key]
                ws.cell(row=row, column=start_col + metric_idx).value = value

    def run(self):
        self.root.mainloop()

if __name__ == "__main__":
    app = ExcelReportApp()
    app.run()
