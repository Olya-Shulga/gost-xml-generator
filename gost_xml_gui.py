#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import xml.etree.ElementTree as ET
import pandas as pd
import os
import re

class XMLGenerator(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Генератор XML по данным из Excel")
        self.geometry("750x500")
        self.minsize(750, 500)
        self.resizable(True, True)

        self.excel_path = tk.StringVar()
        self.output_dir = tk.StringVar()
        self.process_mode = tk.StringVar(value="first")
        self.row_range = tk.StringVar()
        
        self._build_ui()

    def _build_ui(self):
        # Основной фрейм с отступами
        main_frame = ttk.Frame(self, padding="10")
        main_frame.grid(row=0, column=0, sticky="nsew")
        
        # Настройка весов для растягивания
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        pad = 5
        
        # === Файл Excel ===
        ttk.Label(
            main_frame, text="Файл Excel с данными:").grid(row=0, column=0, sticky="w", pady=pad)
        ttk.Entry(main_frame, textvariable=self.excel_path, width=60).grid(row=0, column=1, sticky="ew", padx=pad, pady=pad)
        ttk.Button(main_frame, text="Обзор", command=self._browse_excel).grid(row=0, column=2, pady=pad)

        # === Папка вывода ===
        ttk.Label(main_frame, text="Папка для сохранения:").grid(row=1, column=0, sticky="w", pady=pad)
        ttk.Entry(main_frame, textvariable=self.output_dir, width=60).grid(row=1, column=1, sticky="ew", padx=pad, pady=pad)
        ttk.Button(main_frame, text="Обзор", command=self._browse_output).grid(row=1, column=2, pady=pad)

        # === Режим обработки ===
        mode_frame = ttk.LabelFrame(main_frame, text="Режим обработки", padding="10")
        mode_frame.grid(row=2, column=0, columnspan=3, sticky="ew", pady=pad)
        mode_frame.columnconfigure(1, weight=1)
        
        ttk.Radiobutton(mode_frame, text="Только первая строка", variable=self.process_mode, 
                       value="first", command=self._toggle_row_range).grid(row=0, column=0, sticky="w", pady=3)
        ttk.Radiobutton(mode_frame, text="Все заполненные строки", variable=self.process_mode, 
                       value="all", command=self._toggle_row_range).grid(row=1, column=0, sticky="w", pady=3)
        ttk.Radiobutton(mode_frame, text="Конкретные строки (например, 7-10 или 3,5,8):", 
                       variable=self.process_mode, value="range", command=self._toggle_row_range).grid(row=2, column=0, sticky="w", pady=3)
        
        self.row_range_entry = ttk.Entry(mode_frame, textvariable=self.row_range, width=30)
        self.row_range_entry.grid(row=2, column=1, sticky="w", padx=pad, pady=3)
        self.row_range_entry.config(state='disabled')
        
        ttk.Radiobutton(mode_frame, text="Пустой XML (все поля с прочерками)", variable=self.process_mode, 
                       value="empty").grid(row=3, column=0, sticky="w", pady=3)

        # === Кнопка генерации ===
        ttk.Button(main_frame, text="📄 Сгенерировать XML", command=self._generate).grid(row=3, column=1, pady=20)

        # === Статус ===
        self.status = ttk.Label(main_frame, text="Ожидание...", foreground="gray", wraplength=700)
        self.status.grid(row=4, column=0, columnspan=3, pady=pad, sticky="ew")
        
        # === Прогресс бар ===
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.grid(row=5, column=0, columnspan=3, sticky="ew", pady=pad)

    def _toggle_row_range(self):
        """Включает/выключает поле ввода диапазона строк"""
        if self.process_mode.get() == "range":
            self.row_range_entry.config(state='normal')
        else:
            self.row_range_entry.config(state='disabled')

    def _browse_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel файлы", "*.xlsx *.xls")])
        if path:
            self.excel_path.set(path)
            # По умолчанию ставим папку с Excel как папку вывода
            if not self.output_dir.get():
                self.output_dir.set(os.path.dirname(path))

    def _browse_output(self):
        path = filedialog.askdirectory()
        if path:
            self.output_dir.set(path)

    def _get_file_extension(self, file_name: str) -> str:
        """Возвращает расширение файла в нижнем регистре (например, '.docx')"""
        if not file_name or file_name.strip() in ("-", ""):
            return ""
        # os.path.splitext корректно обрабатывает несколько точек в имени
        _, ext = os.path.splitext(file_name)
        return ext.lower()

    def _build_xml(self, data: dict) -> ET.Element:
        """Формирует XML-дерево строго по вашей структуре"""
        doc = ET.Element("document")

        ET.SubElement(doc, "designator").text = data.get("designator", "-")
        ET.SubElement(doc, "title").text = data.get("title", "-")

        legal = ET.SubElement(doc, "legal_owner")
        ET.SubElement(legal, "organization_name").text = data.get("organization_name", "-")
        ET.SubElement(legal, "organization_code").text = data.get("organization_code", "-")
        ET.SubElement(legal, "organization_full_name").text = data.get("organization_full_name", "-")

        author = ET.SubElement(doc, "author")
        ET.SubElement(author, "person_name").text = data.get("person_name", "-")
        ET.SubElement(author, "person_role").text = data.get("person_role", "-")
        ET.SubElement(author, "person_department").text = data.get("person_department", "-")
        ET.SubElement(author, "person_organization").text = data.get("person_organization", "-")

        ET.SubElement(doc, "doc_description").text = data.get("doc_description", "-")
        ET.SubElement(doc, "language").text = data.get("language", "-")

        ver = ET.SubElement(doc, "version")
        ET.SubElement(ver, "version_id").text = data.get("version_id", "-")
        ET.SubElement(ver, "version_date").text = data.get("version_date", "-")

        rev = ET.SubElement(doc, "revision")
        ET.SubElement(rev, "revision_id").text = data.get("revision_id", "-")
        ET.SubElement(rev, "revision_date").text = data.get("revision_date", "-")

        ET.SubElement(doc, "directive_ref").text = data.get("directive_ref", "-")
        ET.SubElement(doc, "replaced_doc").text = data.get("replaced_doc", "-")

        src = ET.SubElement(doc, "source_doc")
        ET.SubElement(src, "doc_designator").text = data.get("source_doc_designator", "-")
        ET.SubElement(src, "doc_version").text = data.get("source_doc_version", "-")
        ET.SubElement(src, "doc_form").text = data.get("doc_form", "-")
        ET.SubElement(src, "doc_format").text = data.get("doc_format", "-")
        ET.SubElement(src, "doc_creating_system").text = data.get("doc_creating_system", "-")
        ET.SubElement(src, "doc_location").text = data.get("doc_location", "-")

        first = ET.SubElement(doc, "first_doc")
        ET.SubElement(first, "doc_designator").text = data.get("first_doc_designator", "-")
        ET.SubElement(first, "doc_title").text = data.get("first_doc_title", "-")

        ET.SubElement(doc, "customer_code").text = data.get("customer_code", "-")
        ET.SubElement(doc, "product_designator").text = data.get("product_designator", "-")

        cont = ET.SubElement(doc, "doc_content")
        ET.SubElement(cont, "file_name").text = data.get("file_name", "-")
        ET.SubElement(cont, "file_size").text = str(data.get("file_size", "-"))
        ET.SubElement(cont, "file_format").text = data.get("file_format", "-")
        ET.SubElement(cont, "scale").text = data.get("scale", "-")
        ET.SubElement(cont, "unit_of_measure").text = data.get("unit_of_measure", "-")
        ET.SubElement(cont, "projection_method").text = data.get("projection_method", "-")
        ET.SubElement(cont, "sheet_size").text = data.get("sheet_size", "-")
        ET.SubElement(cont, "sheet_number").text = str(data.get("sheet_number", "-"))
        ET.SubElement(cont, "creating_system").text = data.get("creating_system", "-")
        ET.SubElement(cont, "hash").text = data.get("hash", "-")
        ET.SubElement(cont, "hash_alg").text = data.get("hash_alg", "ГОСТ 34.11")

        return doc

    def _parse_row_range(self, range_str: str, max_row: int) -> list:
        """
        Парсит строку с диапазоном строк.
        Примеры: "7-10", "3,5,8", "1-5,8,10-12"
        Возвращает список индексов строк (0-based)
        """
        indices = set()
        parts = range_str.split(',')
        
        for part in parts:
            part = part.strip()
            if '-' in part:
                # Диапазон типа "7-10"
                match = re.match(r'(\d+)\s*-\s*(\d+)', part)
                if match:
                    start, end = int(match.group(1)), int(match.group(2))
                    # Конвертируем в 0-based индексы (строка 1 = индекс 0)
                    start_idx = max(0, start - 1)
                    end_idx = min(max_row, end)
                    indices.update(range(start_idx, end_idx))
            else:
                # Отдельный номер строки
                try:
                    row_num = int(part)
                    # Конвертируем в 0-based индекс
                    if 1 <= row_num <= max_row:
                        indices.add(row_num - 1)
                except ValueError:
                    pass
        
        return sorted(list(indices))

    def _get_empty_data(self) -> dict:
        """Возвращает словарь с прочерками для всех полей"""
        return {
            "designator": "-",
            "title": "-",
            "organization_name": "-",
            "organization_code": "-",
            "organization_full_name": "-",
            "person_name": "-",
            "person_role": "-",
            "person_department": "-",
            "person_organization": "-",
            "doc_description": "-",
            "language": "-",
            "version_id": "-",
            "version_date": "-",
            "revision_id": "-",
            "revision_date": "-",
            "directive_ref": "-",
            "replaced_doc": "-",
            "source_doc_designator": "-",
            "source_doc_version": "-",
            "doc_form": "-",
            "doc_format": "-",
            "doc_creating_system": "-",
            "doc_location": "-",
            "first_doc_designator": "-",
            "first_doc_title": "-",
            "customer_code": "-",
            "product_designator": "-",
            "file_name": "-",
            "file_size": "-",
            "file_format": "-",
            "scale": "-",
            "unit_of_measure": "-",
            "projection_method": "-",
            "sheet_size": "-",
            "sheet_number": "-",
            "creating_system": "-",
            "hash": "-",
            "hash_alg": "ГОСТ 34.11"
        }

    def _generate(self):
        excel_file = self.excel_path.get()
        output_dir = self.output_dir.get()
        
        if not excel_file:
            messagebox.showwarning("Внимание", "Выберите файл Excel.")
            return
        
        if not output_dir:
            messagebox.showwarning("Внимание", "Выберите папку для сохранения XML.")
            return
        
        if not os.path.exists(output_dir):
            messagebox.showerror("Ошибка", f"Папка не существует:\n{output_dir}")
            return

        mode = self.process_mode.get()
        
        # Для режима "пустой XML" не нужно читать Excel
        if mode == "empty":
            self._generate_empty_xml(output_dir)
            return

        self.status.config(text="Чтение данных...", foreground="blue")
        self.progress.start()
        self.update()

        try:
            df = pd.read_excel(excel_file, engine='openpyxl')
            if df.empty:
                raise ValueError("Excel-файл пуст.")

            # Заменяем NaN на None для удобной проверки
            df = df.where(pd.notna(df), None)
            
            # Определяем, какие строки обрабатывать
            if mode == "first":
                rows_to_process = [0]  # Только первая строка (индекс 0)
            elif mode == "all":
                # Фильтруем только заполненные строки
                df_filled = df.dropna(how='all')
                rows_to_process = df_filled.index.tolist()
            elif mode == "range":
                range_str = self.row_range.get().strip()
                if not range_str:
                    raise ValueError("Укажите диапазон строк (например, 7-10 или 3,5,8)")
                rows_to_process = self._parse_row_range(range_str, len(df))
                if not rows_to_process:
                    raise ValueError("Не удалось распарсить диапазон строк или строки выходят за пределы файла")
            else:
                rows_to_process = [0]

            created_files = []
            errors = []

            for idx in rows_to_process:
                try:
                    row = df.iloc[idx]
                    # Преобразуем строку в словарь
                    data = row.to_dict()
                    # Заменяем None на "-"
                    data = {k: (str(v).strip() if v is not None else "-") for k, v in data.items()}

                    root = self._build_xml(data)
                    
                    # Форматирование отступов (Python 3.9+)
                    try:
                        ET.indent(root, space="  ")
                    except AttributeError:
                        pass

                    # Имя файла: designator.расширение_файла или file_name.xml
                    designator = data.get("designator", "-").strip()
                    file_name = data.get("file_name", "-").strip()
                    
                    # Получаем расширение в нижнем регистре через отдельный метод
                    file_ext = self._get_file_extension(file_name)
                    
                    # Формируем базовое имя
                    if designator and designator != "-":
                        # designator + расширение файла
                        base_name = designator + file_ext
                    elif file_name and file_name != "-":
                        # Если designator пустой, берём имя файла без расширения
                        base_name = os.path.splitext(file_name)[0]
                    else:
                        # Если всё пусто
                        base_name = f"document_{idx+1}"
                    
                    # Очищаем имя от запрещённых в Windows символов
                    base_name = base_name.replace("/", "_").replace("\\", "_").replace(":", "_")
                    base_name = base_name.replace("<", "_").replace(">", "_").replace("|", "_")
                    base_name = base_name.replace("?", "_").replace("*", "_").replace('"', "_").strip()
                    
                    # Итоговое имя с расширением .xml
                    out_name = f"{base_name}.xml"
                    out_path = os.path.join(output_dir, out_name)

                    tree = ET.ElementTree(root)
                    tree.write(out_path, encoding="utf-8", xml_declaration=True)
                    
                    created_files.append(out_name)

                except Exception as e:
                    errors.append(f"Строка {idx+1}: {str(e)}")

            self.progress.stop()
            
            # Формируем итоговое сообщение
            success_msg = f"✅ Успешно создано файлов: {len(created_files)}"
            if errors:
                success_msg += f"\n\n❌ Ошибок: {len(errors)}"
            
            self.status.config(text=success_msg.split('\n')[0], foreground="green")
            
            msg = success_msg
            if created_files and len(created_files) <= 15:
                msg += "\n\nСозданные файлы:\n" + "\n".join(f"  • {f}" for f in created_files)
            elif created_files:
                msg += f"\n\nПоказаны первые 15 из {len(created_files)}:"
                msg += "\n" + "\n".join(f"  • {f}" for f in created_files[:15])
                
            if errors:
                msg += "\n\nОшибки:\n" + "\n".join(f"  • {e}" for e in errors[:5])
                if len(errors) > 5:
                    msg += f"\n  ... и ещё {len(errors)-5}"
            
            messagebox.showinfo("Готово", msg)

        except Exception as e:
            self.progress.stop()
            self.status.config(text="❌ Ошибка", foreground="red")
            messagebox.showerror("Ошибка", str(e))

    def _generate_empty_xml(self, output_dir: str):
        """Генерирует пустой XML со всеми прочерками"""
        try:
            data = self._get_empty_data()
            root = self._build_xml(data)
            
            # Форматирование отступов
            try:
                ET.indent(root, space="  ")
            except AttributeError:
                pass

            out_name = "empty_document.xml"
            out_path = os.path.join(output_dir, out_name)

            tree = ET.ElementTree(root)
            tree.write(out_path, encoding="utf-8", xml_declaration=True)

            self.status.config(text="✅ Пустой XML создан!", foreground="green")
            messagebox.showinfo("Успех", f"Пустой XML создан:\n{out_path}")
            
        except Exception as e:
            self.status.config(text="❌ Ошибка", foreground="red")
            messagebox.showerror("Ошибка", f"Не удалось создать пустой XML:\n{str(e)}")

if __name__ == "__main__":
    app = XMLGenerator()
    app.mainloop()
