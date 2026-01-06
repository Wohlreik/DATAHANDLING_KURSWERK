import queries
import random
import re
import sqlite3
import tkinter as tk

from datetime import datetime
from lib.docx import Document
from lib.docx.enum.text import WD_ALIGN_PARAGRAPH
from lib.docx.shared import Cm
from os import path
from sqlite3 import Error
from typing import Any
from typing import List
from typing import Type, Protocol, runtime_checkable
from tkinter import messagebox
from tkinter.ttk import Combobox
from tkinter.ttk import Notebook
from tkinter.ttk import Treeview


@runtime_checkable
class DataWrapperInterface(Protocol):
    def validate(self) -> bool: ...

    def build_query(self) -> str: ...


@runtime_checkable
class BehaviourInterface(Protocol):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None: ...

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None: ...

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None: ...

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None: ...


class ManufacturersTableBehaviour(BehaviourInterface):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None:
        columns = ('id', 'manufacturer_name', 'manufacturer_country')
        table.config(columns=columns)
        table.config(show='headings')
        table.heading('id', text='#')
        table.heading('manufacturer_name', text='Производитель')
        table.heading('manufacturer_country', text='Страна производителя')
        table.column('id', width=40)
        table.bind("<<TreeviewSelect>>", lambda t: app.set_manufacturer_row_id(app.on_other_table_selected(table)))
        table.delete(*table.get_children())
        if app.connection is not None:
            manufacturers = QueryExecution.read_query(app, query=queries.get_all_manufacturers)
            for manufacturer in manufacturers:
                table.insert('', 'end', values=manufacturer)
            items = table.get_children()
            for item in items:
                current_values = table.item(item)['values']
                db_id = current_values[0]
                if current_values is not None:
                    new_values = (db_id, *current_values[1:])
                    table.item(item, values=new_values)

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None:
        app.insert_manufacturers_window = tk.Tk()
        app.insert_manufacturers_window.title("Панель управления :: Производители -> Добавить")
        app.insert_manufacturers_window.geometry("600x200")
        app.insert_manufacturers_window.resizable(width=False, height=False)
        app.configure_manufacturers_panel(table)
        app.insert_manufacturers_window.mainloop()

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None:
        if app.selected_manufacturers_row_id != -1:
            QueryExecution.execute_query(app, f"""DELETE FROM manufacturers WHERE id = {app.selected_manufacturers_row_id}""")
            ManufacturersTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице перед удалением!')

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None:
        if query := wrapper.build_query():
            QueryExecution.execute_query(app, query)
            ManufacturersTableBehaviour.update_table(app, table)
            app.refresh_manufacturer_names()
            app.insert_manufacturers_window.destroy()
            messagebox.showinfo('INFO', 'Данные успешно добавлены!')
        else:
            messagebox.showerror('ERROR', 'Необходимо заполнить поля перед добавлением!')


class CarModelsTableBehaviour(BehaviourInterface):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None:
        columns = ('id', 'manufacturer_name', 'model_name', 'release_date')
        table.config(columns=columns)
        table.config(show='headings')
        table.heading('id', text='#')
        table.heading('manufacturer_name', text='Производитель')
        table.heading('model_name', text='Модель автомобиля')
        table.heading('release_date', text='Дата выпуска')
        table.column('id', width=40)
        table.bind("<<TreeviewSelect>>", lambda t: app.set_car_models_row_id(app.on_other_table_selected(table)))
        table.delete(*table.get_children())
        if app.connection is not None:
            car_models = QueryExecution.read_query(app, query=queries.get_all_car_models)
            for car_model in car_models:
                table.insert('', 'end', values=car_model)
            items = table.get_children()
            for item in items:
                current_values = table.item(item)['values']
                db_id = current_values[0]
                if current_values is not None:
                    new_values = (db_id, *current_values[1:])
                    table.item(item, values=new_values)

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None:
        app.insert_car_models_window = tk.Tk()
        app.insert_car_models_window.title("Панель управления :: Модели автомобилей -> Добавить")
        app.insert_car_models_window.geometry("600x260")
        app.insert_car_models_window.resizable(width=False, height=False)
        app.configure_car_models_panel(table)
        app.insert_car_models_window.mainloop()

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None:
        if app.selected_car_models_row_id != -1:
            QueryExecution.execute_query(app, f"""DELETE FROM car_models WHERE id = {app.selected_car_models_row_id}""")
            CarModelsTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице перед удалением!')

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None:
        if query := wrapper.build_query():
            QueryExecution.execute_query(app, query)
            CarModelsTableBehaviour.update_table(app, table)
            app.refresh_car_model_names()
            app.insert_car_models_window.destroy()
            messagebox.showinfo('INFO', 'Данные успешно добавлены!')
        else:
            messagebox.showerror('ERROR', 'Необходимо заполнить поля перед добавлением!')


class SuppliersTableBehaviour(BehaviourInterface):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None:
        columns = ('id', 'supplier_name', 'manufacturer_country')
        table.config(columns=columns)
        table.config(show='headings')
        table.heading('id', text='#')
        table.heading('supplier_name', text='Поставщик')
        table.heading('manufacturer_country', text='Поставка из какой страны')
        table.column('id', width=40)
        table.bind("<<TreeviewSelect>>", lambda t: app.set_suppliers_row_id(app.on_other_table_selected(table)))
        table.delete(*table.get_children())
        if app.connection is not None:
            suppliers = QueryExecution.read_query(app, query=queries.get_all_suppliers)
            for supplier in suppliers:
                table.insert('', 'end', values=supplier)
            items = table.get_children()
            for item in items:
                current_values = table.item(item)['values']
                db_id = current_values[0]
                if current_values is not None:
                    new_values = (db_id, *current_values[1:])
                    table.item(item, values=new_values)

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None:
        app.insert_suppliers_window = tk.Tk()
        app.insert_suppliers_window.title("Панель управления :: Поставщики -> Добавить")
        app.insert_suppliers_window.geometry("600x200")
        app.insert_suppliers_window.resizable(width=False, height=False)
        app.configure_suppliers_window(table)
        app.insert_suppliers_window.mainloop()

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None:
        if app.selected_suppliers_row_id != -1:
            QueryExecution.execute_query(app, f"""DELETE FROM suppliers WHERE id = {app.selected_suppliers_row_id}""")
            SuppliersTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице перед удалением!')

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None:
        if query := wrapper.build_query():
            QueryExecution.execute_query(app, query)
            SuppliersTableBehaviour.update_table(app, table)
            app.insert_suppliers_window.destroy()
            app.refresh_supplier_names()
            messagebox.showinfo('INFO', 'Данные успешно добавлены!')
        else:
            messagebox.showerror('ERROR', 'Необходимо заполнить поля перед добавлением!')


class EmployeesTableBehaviour(BehaviourInterface):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None:
        columns = ('id', 'employee_name', 'employee_post')
        table.config(columns=columns)
        table.config(show='headings')
        table.heading('id', text='#')
        table.heading('employee_name', text='ФИО сотрудника')
        table.heading('employee_post', text='Должность')
        table.column('id', width=40)
        table.bind("<<TreeviewSelect>>", lambda t: app.set_employees_row_id(app.on_other_table_selected(table)))
        table.delete(*table.get_children())
        if app.connection is not None:
            employees = QueryExecution.read_query(app, query=queries.get_all_employees)
            for employee in employees:
                table.insert('', 'end', values=employee)
            items = table.get_children()
            for item in items:
                current_values = table.item(item)['values']
                db_id = current_values[0]
                if current_values is not None:
                    new_values = (db_id, *current_values[1:])
                    table.item(item, values=new_values)

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None:
        app.insert_employees_window = tk.Tk()
        app.insert_employees_window.title("Панель управления :: Сотрудники -> Добавить")
        app.insert_employees_window.geometry("600x200")
        app.insert_employees_window.resizable(width=False, height=False)
        app.configure_employees_panel(table)
        app.insert_employees_window.mainloop()

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None:
        if app.selected_employees_row_id != -1:
            QueryExecution.execute_query(app, f"""DELETE FROM employees WHERE id = {app.selected_employees_row_id}""")
            EmployeesTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице перед удалением!')

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None:
        if query := wrapper.build_query():
            QueryExecution.execute_query(app, query)
            EmployeesTableBehaviour.update_table(app, table)
            app.insert_employees_window.destroy()
            app.refresh_employee_names()
            app.refresh_employee_posts()
            messagebox.showinfo('INFO', 'Данные успешно добавлены!')
        else:
            messagebox.showerror('ERROR', 'Необходимо заполнить данные перед добавлением!')


class CustomersTableBehaviour(BehaviourInterface):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None:
        columns = ('id', 'customer_name', 'customer_phone')
        table.config(columns=columns)
        table.config(show='headings')
        table.heading('id', text='#')
        table.heading('customer_name', text='ФИО заказчика')
        table.heading('customer_phone', text='Телефон')
        table.column('id', width=40)
        table.bind("<<TreeviewSelect>>", lambda t: app.set_customers_row_id(app.on_other_table_selected(table)))
        table.delete(*table.get_children())
        if app.connection is not None:
            customers = QueryExecution.read_query(app, query=queries.get_all_customers)
            for customer in customers:
                table.insert('', 'end', values=customer)
            items = table.get_children()
            for item in items:
                current_values = table.item(item)['values']
                db_id = current_values[0]
                if current_values is not None:
                    new_values = (db_id, *current_values[1:])
                    table.item(item, values=new_values)

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None:
        app.insert_customers_window = tk.Tk()
        app.insert_customers_window.title("Панель управления :: Заказчики -> Добавить")
        app.insert_customers_window.geometry("600x200")
        app.insert_customers_window.resizable(width=False, height=False)
        app.configure_customers_panel(table)
        app.insert_customers_window.mainloop()

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None:
        if app.selected_customers_row_id != -1:
            QueryExecution.execute_query(app, f"""DELETE FROM customers WHERE id = {app.selected_customers_row_id}""")
            CustomersTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице перед удалением!')

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None:
        if query := wrapper.build_query():
            QueryExecution.execute_query(app, query)
            CustomersTableBehaviour.update_table(app, table)
            app.insert_customers_window.destroy()
            app.refresh_customer_names()
            messagebox.showinfo('INFO', 'Данные успешно добавлены!')
        else:
            messagebox.showerror('ERROR', 'Необходимо заполнить поля перед добавлением!')


class DetailTypesTableBehaviour(BehaviourInterface):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None:
        columns = ('id', 'detail_type_name', 'detail_type_description')
        table.config(columns=columns)
        table.config(show='headings')
        table.heading('id', text='#')
        table.heading('detail_type_name', text='Название типа детали')
        table.heading('detail_type_description', text='Описание типа детали')
        table.column('id', width=40)
        table.bind("<<TreeviewSelect>>", lambda t: app.set_detail_types_row_id(app.on_other_table_selected(table)))
        table.delete(*table.get_children())
        if app.connection is not None:
            detail_types = QueryExecution.read_query(app, query=queries.get_all_detail_types)
            for detail_type in detail_types:
                table.insert('', 'end', values=detail_type)
            items = table.get_children()
            for item in items:
                current_values = table.item(item)['values']
                db_id = current_values[0]
                if current_values is not None:
                    new_values = (db_id, *current_values[1:])
                    table.item(item, values=new_values)

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None:
        app.insert_detail_types_window = tk.Tk()
        app.insert_detail_types_window.title("Панель управления :: Типы деталей -> Добавить")
        app.insert_detail_types_window.geometry("600x200")
        app.insert_detail_types_window.resizable(width=False, height=False)
        app.configure_detail_types_panel(table)
        app.insert_detail_types_window.mainloop()

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None:
        if app.selected_detail_types_row_id != -1:
            QueryExecution.execute_query(app, f"""DELETE FROM detail_types WHERE id = {app.selected_detail_types_row_id}""")
            DetailTypesTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице перед удалением!')

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None:
        if query := wrapper.build_query():
            QueryExecution.execute_query(app, query)
            DetailTypesTableBehaviour.update_table(app, table)
            app.insert_detail_types_window.destroy()
            app.refresh_detail_type_names()
            messagebox.showinfo('INFO', 'Данные успешно добавлены!')
        else:
            messagebox.showerror('ERROR', 'Необходимо заполнить данные перед добавлением!')


class DetailsTableBehaviour(BehaviourInterface):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None:
        columns = ('id', 'detail_name', 'detail_type_name', 'car_model_name', 'supplier_name', 'warranty', 'price', 'status')
        table.config(columns=columns)
        table.config(show='headings')
        table.heading('id', text='#')
        table.heading('detail_name', text='Название детали')
        table.heading('detail_type_name', text='Тип детали')
        table.heading('car_model_name', text='Модель автомобиля')
        table.heading('supplier_name', text='Поставщик')
        table.heading('warranty', text='Гарантия (лет)')
        table.heading('price', text='Цена (руб.)')
        table.heading('status', text='Состояние')
        table.column('id', width=40)
        table.column('warranty', width=100)
        table.column('price', width=100)
        table.bind("<<TreeviewSelect>>", lambda t: app.set_details_row_id(app.on_table_with_status_selected(table, 'details')))
        table.delete(*table.get_children())
        if app.connection is not None:
            details = QueryExecution.read_query(app, query=queries.get_all_details)
            for detail in details:
                table.insert('', 'end', values=detail)
            items = table.get_children()
            for item in items:
                current_values = table.item(item)['values']
                db_id = current_values[0]
                price_value = current_values[6]
                if current_values is not None:
                    try:
                        if price_value is not None:
                            price_value_float_repr = float(price_value)
                            formatted_price_value = f'{price_value_float_repr:.2f} ₽'.replace(',', ' ')
                        else:
                            formatted_price_value = '0.00 ₽'
                    except (ValueError, TypeError):
                        formatted_price_value = str(price_value) if price_value is not None else '0.00 ₽'
                    new_values = (db_id, current_values[1], current_values[2], current_values[3], current_values[4], current_values[5], formatted_price_value, current_values[7])
                    table.item(item, values=new_values)

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None:
        app.insert_details_window = tk.Tk()
        app.insert_details_window.title("Панель управления :: Детали -> Добавить")
        app.insert_details_window.geometry("600x470")
        app.insert_details_window.resizable(width=False, height=False)
        app.configure_details_panel(table)
        app.insert_details_window.mainloop()

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None:
        if app.selected_details_row_id != -1:
            QueryExecution.execute_query(app, f"DELETE FROM details WHERE id = {app.selected_details_row_id}")
            DetailsTableBehaviour.update_table(app, table)
            app.insert_details_window.destroy()
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице перед удалением!')

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None:
        if query := wrapper.build_query():
            QueryExecution.execute_query(app, query)
            DetailsTableBehaviour.update_table(app, table)
            app.refresh_detail_names()
            app.insert_details_window.destroy()
            messagebox.showinfo('INFO', 'Данные успешно добавлены!')
        else:
            messagebox.showerror('ERROR', 'Необходимо заполнить поля перед добавлением!')

    @staticmethod
    def on_available_detail_checked(app: MainApplication, table: Treeview) -> None:
        if app.selected_details_row_id != -1:
            query_to_execute: str = None
            if app.available_detail_state.get():
                query_to_execute = f"""UPDATE details SET status = 2 WHERE id = {app.selected_details_row_id}"""
            if not app.available_detail_state.get():
                query_to_execute = f"""UPDATE details SET status = 1 WHERE id = {app.selected_details_row_id}"""
            QueryExecution.execute_query(app, query_to_execute)
            app.available_detail_state.set(not app.available_detail_state.get())
            DetailsTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице для изменения состояния!')


class CustomsTableBehaviour(BehaviourInterface):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None:
        if table is not None:
            columns = ('id', 'date_of_delivery', 'date_of_completion', 'description', 'employee_name', 'customer_name', 'status', 'total_quantity', 'detail_names', 'total_earning')
            table.config(columns=columns)
            table.config(show='headings')
            table.heading('id', text='#')
            table.heading('date_of_delivery', text='Дата оформления')
            table.heading('date_of_completion', text='Дата выполнения')
            table.heading('description', text='Описание')
            table.heading('employee_name', text='Кто выполняет заказ')
            table.heading('customer_name', text='Заказчик')
            table.heading('status', text='Состояние')
            table.heading('total_quantity', text='Кол-во деталей в заказе')
            table.heading('detail_names', text='Детали в заказе')
            table.heading('total_earning', text='Суммарная выручка')
            table.column('id', width=40)
            table.column('date_of_delivery', width=100)
            table.column('date_of_completion', width=100)
            table.column('status', width=100)
            table.column('total_quantity', width=40)
            table.bind("<<TreeviewSelect>>", lambda t: app.set_customs_row_id(app.on_table_with_status_selected(table, 'customs')))
            table.delete(*table.get_children())
            if app.connection is not None:
                customs = QueryExecution.read_query(app, query=queries.get_all_customs)
                for custom in customs:
                    table.insert('', 'end', values=custom)
                items = table.get_children()
                for item in items:
                    current_values = table.item(item)['values']
                    db_id = current_values[0]
                    price_value = current_values[9]
                    if current_values is not None:
                        try:
                            if price_value is not None:
                                price_value_float_repr = float(price_value)
                                formatted_price_value = f'{price_value_float_repr:.2f} ₽'.replace(',', ' ')
                            else:
                                formatted_price_value = '0.00 ₽'
                        except (ValueError, TypeError):
                            formatted_price_value = str(price_value) if price_value is not None else '0.00 ₽'
                        new_values = (db_id, current_values[1], current_values[2], current_values[3], current_values[4], current_values[5], current_values[6], current_values[7], current_values[8],
                                      formatted_price_value)
                        table.item(item, values=new_values)

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None:
        app.insert_customs_window = tk.Tk()
        app.insert_customs_window.title("Панель управления :: Заказы -> Добавить")
        app.insert_customs_window.geometry("900x400")
        app.insert_customs_window.resizable(width=False, height=False)
        app.configure_customs_panel(table)
        app.insert_customs_window.mainloop()

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None:
        if app.selected_customs_row_id != -1:
            QueryExecution.execute_query(app, f"""DELETE FROM customs WHERE id = {app.selected_customs_row_id}""")
            CustomsTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице перед удалением!')

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None:
        if query := wrapper.build_query():
            QueryExecution.execute_query(app, query)
            CustomsTableBehaviour.update_table(app, table)
            app.refresh_custom_descriptions()
            app.insert_customs_window.destroy()
            messagebox.showinfo('INFO', 'Данные успешно добавлены!')
        else:
            messagebox.showerror('ERROR', 'Необходимо заполнить поля перед добавлением!')

    @staticmethod
    def on_available_custom_checked(app: MainApplication, table: Treeview) -> None:
        if app.selected_customs_row_id != -1:
            query_to_execute: str = None
            if app.available_custom_state.get():
                query_to_execute = f"""UPDATE customs SET status_id = 1, date_of_completion = NULL WHERE id = {app.selected_customs_row_id};"""
            if not app.available_custom_state.get():
                completion_date = app.get_current_data_format_string()
                query_to_execute = f"""UPDATE customs SET status_id = 2, date_of_completion = \'{completion_date}\' WHERE id = {app.selected_customs_row_id};"""
            QueryExecution.execute_query(app, query_to_execute)
            app.available_custom_state.set(not app.available_custom_state.get())
            app.refresh_available_customs()
            app.refresh_customs_previews()
            app.refresh_custom_descriptions()
            CustomsTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице для изменения состояния!')


class SalesTableBehaviour(BehaviourInterface):
    @staticmethod
    def update_table(app: MainApplication, table: Treeview) -> None:
        if table is not None:
            columns = ('id', 'custom_description', 'detail_name', 'quantity', 'price_at_order')
            table.config(columns=columns)
            table.config(show='headings')
            table.heading('id', text='#')
            table.heading('custom_description', text='Описание заказа')
            table.heading('detail_name', text='Название детали')
            table.heading('quantity', text='Количество')
            table.heading('price_at_order', text='Цена при заказе')
            table.column('id', width=40)
            table.bind("<<TreeviewSelect>>", lambda t: app.set_sales_row_id(app.on_other_table_selected(table)))
            table.delete(*table.get_children())
            if app.connection is not None:
                sales = QueryExecution.read_query(app, query=queries.get_all_sales)
                for sale in sales:
                    table.insert('', 'end', values=sale)
                items = table.get_children()
                for item in items:
                    current_values = table.item(item)['values']
                    db_id = current_values[0]
                    price_value = current_values[4]
                    if current_values is not None:
                        try:
                            if price_value is not None:
                                price_value_float_repr = float(price_value)
                                formatted_price_value = f'{price_value_float_repr:.2f} ₽'.replace(',', ' ')
                            else:
                                formatted_price_value = '0.00 ₽'
                        except (ValueError, TypeError):
                            formatted_price_value = str(price_value) if price_value is not None else '0.00 ₽'
                        new_values = (db_id, current_values[1], current_values[2], current_values[3], formatted_price_value)
                        table.item(item, values=new_values)

    @staticmethod
    def insert_into_table(app: MainApplication, table: Treeview) -> None:
        app.insert_sales_window = tk.Tk()
        app.insert_sales_window.title("Панель управления :: Продажи -> Добавить")
        app.insert_sales_window.geometry('600x400')
        app.insert_sales_window.resizable(width=False, height=False)
        app.configure_sales_panel(table)
        app.insert_sales_window.mainloop()

    @staticmethod
    def delete_from_table(app: MainApplication, table: Treeview) -> None:
        if app.selected_sales_row_id != -1:
            QueryExecution.execute_query(app, f"""DELETE FROM sales WHERE id = {app.selected_sales_row_id};""")
            SalesTableBehaviour.update_table(app, table)
        else:
            messagebox.showwarning('WARNING', 'Необходимо выделить строку в таблице перед удалением!')

    @staticmethod
    def try_insert_values_into_table(app: MainApplication, table: Treeview, wrapper: DataWrapperInterface) -> None:
        if query := wrapper.build_query():
            QueryExecution.execute_query(app, query)
            SalesTableBehaviour.update_table(app, table)
            app.insert_sales_window.destroy()
            messagebox.showinfo('INFO', 'Данные успешно добавлены')
        else:
            messagebox.showerror('ERROR', 'Необходимо заполнить поля перед добавлением!')


class DatabaseConnection:
    @staticmethod
    def connect_database() -> sqlite3.Connection:
        return sqlite3.connect('identifier.sqlite')

    @staticmethod
    def close_database(app: MainApplication) -> None:
        if app.connection is not None:
            app.connection.close()


class QueryExecution:
    @staticmethod
    def check_table(app: MainApplication, tablename: str) -> None:
        result = None
        if app.connection is not None:
            cursor = app.connection.cursor()
            cursor.execute(f'SELECT name FROM sqlite_master WHERE type=\'table\' AND name=\'{tablename}\';')
            result = cursor.fetchone()
        return result

    @staticmethod
    def execute_query(app: MainApplication, query: str) -> None:
        if app.connection is not None:
            cursor = app.connection.cursor()
            try:
                cursor.executescript(query)
                app.connection.commit()
                messagebox.showinfo('INFO', f'Запрос выполнен!')
            except Error as e:
                messagebox.showerror('ERROR', f'Ошибка {e}')

    @staticmethod
    def read_query(app: MainApplication, query: str) -> list[Any] | None:
        if app.connection is not None:
            cursor = app.connection.cursor()
            try:
                cursor.execute(query)
                result = cursor.fetchall()
                return result
            except Error as e:
                messagebox.showerror('ERROR', f'Ошибка {e}')
        else:
            return None

    @staticmethod
    def find_id_by_value(table_name: str, column_name: str, search_value: str) -> int | None:
        cursor = application.connection.cursor()
        query = f"""SELECT id from {table_name} WHERE {column_name} = ? LIMIT 1;"""
        cursor.execute(query, (search_value,))
        result = cursor.fetchone()
        return result[0] if result else None

    @staticmethod
    def get_status_by_id(table_name: str, search_id: int) -> int | None:
        cursor = application.connection.cursor()
        query = f"""SELECT status_id from {table_name} WHERE id = ? LIMIT 1;"""
        cursor.execute(query, (search_id,))
        result = cursor.fetchone()
        return result[0] if result else None

    @staticmethod
    def fetch_values_from_column(app: MainApplication, query: str) -> list[Any] | None:
        if app.connection is not None:
            cursor = app.connection.cursor()
            cursor.execute(query)
            result = [row[0] for row in cursor.fetchall()]
            return result
        else:
            return None


class ManufacturersDataWrapper(DataWrapperInterface):
    def __init__(self, entry_name: tk.Entry, selection_country: Combobox) -> None:
        self.entry_name = entry_name
        self.selection_country = selection_country

    def validate(self) -> bool:
        if (self.entry_name.get() is not None) and (self.selection_country.get() is not None):
            return True
        else:
            return False

    def build_query(self) -> str:
        if self.validate():
            return f"""INSERT INTO manufacturers (manufacturer_name, manufacturer_country) VALUES (\'{self.entry_name.get()}\', \'{self.selection_country.get()}\');"""
        else:
            return ""


class CarModelsDataWrapper(DataWrapperInterface):
    def __init__(self, entry_name: tk.Entry, selection_manufacturer: Combobox, entry_release_date: tk.Entry) -> None:
        self.entry_name = entry_name
        self.selection_manufacturer = selection_manufacturer
        self.entry_release_date = entry_release_date

    def validate(self) -> bool:
        if (self.entry_name.get() is not None) and (self.selection_manufacturer.get() is not None) and (self.entry_release_date.get() is not None) \
                and application.date_pattern.match(self.entry_release_date.get()):
            return True
        else:
            return False

    def build_query(self) -> str:
        if (self.validate()) and (manufacturer_id := QueryExecution.find_id_by_value('manufacturers', 'manufacturer_name', self.selection_manufacturer.get())):
            if manufacturer_id is not None:
                return f"""INSERT INTO car_models (manufacturer_id, model_name, release_date) VALUES (\'{manufacturer_id}\', \'{self.entry_name.get()}\', \'{self.entry_release_date.get()}\');"""
            else:
                return ""
        else:
            return ""


class SuppliersDataWrapper(DataWrapperInterface):
    def __init__(self, entry_name: tk.Entry, selection_country: Combobox) -> None:
        self.entry_name = entry_name
        self.selection_country = selection_country

    def validate(self) -> bool:
        if (self.entry_name.get() is not None) and (self.selection_country.get() is not None):
            return True
        else:
            return False

    def build_query(self) -> str:
        if self.validate():
            return f"""INSERT INTO suppliers (supplier_name, manufacturers_country) VALUES (\'{self.entry_name.get()}\', \'{self.selection_country.get()}\');"""
        else:
            return ""


class EmployeesDataWrapper(DataWrapperInterface):
    def __init__(self, entry_name: tk.Entry, entry_post: tk.Entry) -> None:
        self.entry_name = entry_name
        self.entry_post = entry_post

    def validate(self) -> bool:
        if (self.entry_name.get() is not None) and (self.entry_post.get() is not None):
            return True
        else:
            return False

    def build_query(self) -> str:
        if self.validate():
            return f"""INSERT INTO employees (employee_name, employee_post) VALUES (\'{self.entry_name.get()}\', \'{self.entry_post.get()}\');"""
        else:
            return ""


class CustomersDataWrapper(DataWrapperInterface):
    def __init__(self, entry_name: tk.Entry, entry_phone: tk.Entry) -> None:
        self.entry_name = entry_name
        self.entry_phone = entry_phone

    def validate(self) -> bool:
        if (self.entry_name.get() is not None) and (self.entry_phone.get() is not None and application.phone_pattern.match(str(self.entry_phone.get()))):
            return True
        else:
            return False

    def build_query(self) -> str:
        if self.validate():
            return f"""INSERT INTO customers (customer_name, customer_phone) VALUES (\'{self.entry_name.get()}\', \'{self.entry_phone.get()}\');"""
        else:
            return ""


class DetailTypesDataWrapper(DataWrapperInterface):
    def __init__(self, entry_name: tk.Entry, entry_description: tk.Entry) -> None:
        self.entry_name = entry_name
        self.entry_description = entry_description

    def validate(self) -> bool:
        if (self.entry_name.get() is not None) and (self.entry_description.get() is not None):
            return True
        else:
            return False

    def build_query(self) -> str:
        if self.validate():
            return f"""INSERT INTO detail_types (detail_type_name, detail_type_description) VALUES (\'{self.entry_name.get()}\', \'{self.entry_description.get()}\');"""
        else:
            return ""


class DetailsDataWrapper(DataWrapperInterface):
    def __init__(self, entry_name: tk.Entry, selection_type: Combobox, selection_car_model: Combobox, selection_supplier: Combobox, entry_warranty: tk.Entry, entry_price: tk.Entry) -> None:
        self.entry_name = entry_name
        self.selection_type = selection_type
        self.selection_car_model = selection_car_model
        self.selection_supplier = selection_supplier
        self.entry_warranty = entry_warranty
        self.entry_price = entry_price

    def validate(self) -> bool:
        if (self.entry_name.get() is not None) and (self.selection_type.get() is not None) and (self.selection_car_model.get() is not None) and (self.selection_supplier.get() is not None) \
                and (self.entry_warranty.get() is not None) and (self.entry_price.get() is not None and self.entry_warranty.get().isdigit() and self.entry_price.get().isdigit()):
            return True
        else:
            return False

    def build_query(self) -> str:
        if (self.validate()) and (detail_type_id := QueryExecution.find_id_by_value('detail_types', 'detail_type_name', self.selection_type.get())) \
                and (car_model_id := QueryExecution.find_id_by_value('car_models', 'model_name', self.selection_car_model.get())) \
                and (supplier_id := QueryExecution.find_id_by_value('suppliers', 'supplier_name', self.selection_supplier.get())):
            if (detail_type_id is not None) and (supplier_id is not None):
                return f"""INSERT INTO details (detail_name, detail_type_id, car_model_id, supplier_id, warranty, price, status)
                            VALUES (\'{self.entry_name.get()}\', \'{detail_type_id}\', \'{car_model_id}\', \'{supplier_id}\', \'{self.entry_warranty.get()}\', \'{self.entry_price.get()}\', 1);"""
            else:
                return ""
        else:
            return ""


class CustomsDataWrapper(DataWrapperInterface):
    def __init__(self, entry_delivery_date: tk.Entry, entry_description: tk.Entry, selection_employee: Combobox, selection_customer: Combobox) -> None:
        self.entry_delivery_date = entry_delivery_date
        self.entry_description = entry_description
        self.selection_employee = selection_employee
        self.selection_customer = selection_customer

    def validate(self) -> bool:
        if (self.entry_delivery_date.get() is not None) and (self.entry_description.get() is not None) and (self.selection_employee.get() is not None) \
                and (self.selection_customer.get() is not None) and application.date_pattern.match(str(self.entry_delivery_date.get())):
            return True
        else:
            return False

    def build_query(self) -> str:
        if (self.validate()) and (employee_id := QueryExecution.find_id_by_value('employees', 'employee_name', self.selection_employee.get())) \
                and (customer_id := QueryExecution.find_id_by_value('customers', 'customer_name', self.selection_customer.get())):
            return f"""INSERT INTO customs (date_of_delivery, date_of_completion, description, employee_id, customer_id, status_id, total_quantity, detail_names, total_earning)
                        VALUES (\'{self.entry_delivery_date.get()}\', NULL, \'{self.entry_description.get()}\', \'{employee_id}\', \'{customer_id}\', 1, 0, \'НЕТ ДЕТАЛЕЙ\', 0);"""
        else:
            return ""


class SalesDataWrapper(DataWrapperInterface):
    def __init__(self, selection_description: Combobox, selection_detail: Combobox, entry_quantity: tk.Entry) -> None:
        self.selection_description = selection_description
        self.selection_detail = selection_detail
        self.entry_quantity = entry_quantity

    def validate(self) -> bool:
        if (self.selection_description.get() is not None) and (self.selection_detail.get() is not None) and (self.entry_quantity.get() is not None) \
                and (self.entry_quantity.get().isdigit()):
            return True
        else:
            return False

    def build_query(self) -> str:
        if (self.validate()) and (custom_id := QueryExecution.find_id_by_value('customs', 'description', self.selection_description.get())) \
                and (detail_id := QueryExecution.find_id_by_value('details', 'detail_name', self.selection_detail.get())):
            return f"""INSERT INTO sales (custom_id, detail_id, quantity, price_at_order)
                        VALUES (\'{custom_id}\', \'{detail_id}\', \'{self.entry_quantity.get()}\', (SELECT D.price FROM details AS D WHERE D.id = {detail_id}));
                        UPDATE customs SET total_quantity = (SELECT SUM(quantity) FROM sales WHERE sales.custom_id = customs.id);
                        UPDATE customs SET detail_names = (SELECT GROUP_CONCAT(detail_name, ', ') FROM details INNER JOIN sales AS SL ON details.id = SL.detail_id WHERE SL.id = customs.id);
                        UPDATE customs SET total_earning = (SELECT SUM(price_at_order) FROM sales WHERE sales.custom_id = customs.id);"""
        else:
            return ""


class CustomsListPreviewDataWrapper:
    class CustomDataObject:
        def __init__(self, description: str, customer: str, delivery_date: str, status: str):
            self.description = description
            self.customer = customer
            self.delivery_date = delivery_date
            self.status = status
            self.pulled = False

    def __init__(self, data_list: list[CustomDataObject]) -> None:
        self.data_list = data_list

    def insert_data_object(self, custom_object: CustomDataObject) -> None:
        self.data_list.append(custom_object)
        random.shuffle(self.data_list)

    def get_data_object(self) -> CustomDataObject | None:
        for element in self.data_list:
            if not element.pulled:
                break
        else:
            return None
        while True:
            data_object_index = random.randint(0, len(self.data_list) - 1)
            if not self.data_list[data_object_index].pulled:
                custom_data = self.data_list[data_object_index]
                self.data_list[data_object_index].pulled = True
                break
        return custom_data

    def shuffle_data_list(self) -> None:
        random.shuffle(self.data_list)
        for element in self.data_list:
            element.pulled = False


class PreviewCustomLabelsDataWrapper:
    def __init__(self, description_label: tk.Label, customer_label: tk.Label, delivery_date_label: tk.Label, status_label: tk.Label) -> None:
        self.description_label = description_label
        self.customer_label = customer_label
        self.delivery_date_label = delivery_date_label
        self.status_label = status_label

    def set_new_values(self, description: str, customer: str, delivery_date: str, status: str) -> None:
        self.description_label.config(text=f'ОПИСАНИЕ: {description}')
        self.customer_label.config(text=f'ЗАКАЗЧИК: {customer}')
        self.delivery_date_label.config(text=f'ДАТА ЗАКАЗА: {delivery_date}')
        self.status_label.config(text=f'СТАТУС: {status}')

    def reset(self) -> None:
        self.description_label.config(text=f'ОПИСАНИЕ: ОТСУТСТВУЕТ')
        self.customer_label.config(text=f'ЗАКАЗЧИК: ОТСУТСТВУЕТ')
        self.delivery_date_label.config(text=f'ДАТА ЗАКАЗА: ОТСУТСТВУЕТ')
        self.status_label.config(text=f'СТАТУС: ОТСУТСТВУЕТ')


# noinspection PyBroadException
class MainApplication:
    def __init__(self, application_title: str) -> None:
        self.database_connection: DatabaseConnection = DatabaseConnection()
        self.connection: sqlite3.Connection = self.database_connection.connect_database()
        QueryExecution.check_table(self, 'manufacturers')
        QueryExecution.check_table(self, 'car_models')
        QueryExecution.check_table(self, 'suppliers')
        QueryExecution.check_table(self, 'employees')
        QueryExecution.check_table(self, 'customers')
        QueryExecution.check_table(self, 'detail_types')
        QueryExecution.check_table(self, 'details')
        QueryExecution.check_table(self, 'sales')
        QueryExecution.check_table(self, 'customs')
        self.phone_pattern = re.compile(r'^(?:\+7|7|8)-\d{3}-\d{3}-\d{2}-\d{2}$')
        self.date_pattern = re.compile(r'^(?:19|20)\d{2}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01])$')
        self.search_placeholder_text: str = 'Введите здесь название детали и нажмите \"ENTER\" для поиска'
        self.application_title = application_title
        self.main_window: tk.Tk = tk.Tk()
        self.details_search_user_input: str = ''
        self.details_search_field: tk.Entry = None
        self.preview_customs_label_list: list[PreviewCustomLabelsDataWrapper] = []
        self.available_details_report_window: tk.Tk = None
        self.available_details_amount: int = 0
        self.available_details_user_input: str = ''
        self.available_details_report_date: str = ''
        self.available_details_entry_field: tk.Entry = None
        self.completed_customs_report_window: tk.Tk = None
        self.completed_customs_amount: int = 0
        self.completed_customs_total_earnings: str = ''
        self.completed_customs_first_user_input: str = ''
        self.completed_customs_report_first_date: str = ''
        self.completed_customs_first_entry_field: tk.Entry = None
        self.completed_customs_second_user_input: str = ''
        self.completed_customs_report_second_date: str = ''
        self.completed_customs_second_entry_field: tk.Entry = None
        self.available_details_report_button: tk.Button = None
        self.completed_customs_report_button: tk.Button = None
        self.handling_window: tk.Tk = None
        self.handling_button: tk.Button = None
        self.tab_control: Notebook = Notebook()
        self.details_search_result_window: tk.Tk = None
        self.report_by_details_window: tk.Tk = None
        self.report_by_customs_window: tk.Tk = None
        self.insert_manufacturers_window: tk.Tk = None
        self.insert_car_models_window: tk.Tk = None
        self.insert_suppliers_window: tk.Tk = None
        self.insert_employees_window: tk.Tk = None
        self.insert_customers_window: tk.Tk = None
        self.insert_detail_types_window: tk.Tk = None
        self.insert_details_window: tk.Tk = None
        self.insert_customs_window: tk.Tk = None
        self.insert_sales_window: tk.Tk = None
        self.available_detail_state: tk.BooleanVar = tk.BooleanVar(value=True)
        self.available_custom_state: tk.BooleanVar = tk.BooleanVar(value=True)
        self.available_detail_checkbox: tk.Checkbutton = None
        self.available_custom_checkbox: tk.Checkbutton = None
        self.manufacturers_data_wrapper: ManufacturersDataWrapper
        self.car_models_data_wrapper: CarModelsDataWrapper
        self.suppliers_data_wrapper: SuppliersDataWrapper
        self.employees_data_wrapper: EmployeesDataWrapper
        self.customers_data_wrapper: CustomersDataWrapper
        self.detail_types_data_wrapper: DetailTypesDataWrapper
        self.details_data_wrapper: DetailsDataWrapper
        self.customs_data_wrapper: CustomsDataWrapper
        self.sales_data_wrapper: SalesDataWrapper
        self.current_preview_customs_wrapper: CustomsListPreviewDataWrapper = CustomsListPreviewDataWrapper(data_list=[])
        self.selected_manufacturers_row_id: int = -1
        self.selected_car_models_row_id: int = -1
        self.selected_suppliers_row_id: int = -1
        self.selected_employees_row_id: int = -1
        self.selected_customers_row_id: int = -1
        self.selected_detail_types_row_id: int = -1
        self.selected_details_row_id: int = -1
        self.selected_customs_row_id: int = -1
        self.selected_sales_row_id: int = -1
        self.countries: list = ['Германия', 'Япония', 'США', 'Италия', 'Франция', 'Великобритания', 'Россия', 'Китай']
        self.current_preview_customs: list = QueryExecution.read_query(self, query=queries.get_all_preview_customs)
        self.current_manufacturer_names: list = QueryExecution.fetch_values_from_column(self, query=queries.get_current_manufacturer_names)
        self.current_car_model_names: list = QueryExecution.fetch_values_from_column(self, query=queries.get_current_car_model_names)
        self.current_detail_type_names: list = QueryExecution.fetch_values_from_column(self, query=queries.get_current_detail_type_names)
        self.current_detail_names: list = QueryExecution.fetch_values_from_column(self, query=queries.get_current_detail_names)
        self.current_supplier_names: list = QueryExecution.fetch_values_from_column(self, query=queries.get_current_supplier_names)
        self.current_employee_names: list = QueryExecution.fetch_values_from_column(self, query=queries.get_current_employee_names)
        self.current_employee_posts: list = QueryExecution.fetch_values_from_column(self, query=queries.get_current_employee_posts)
        self.current_customer_names: list = QueryExecution.fetch_values_from_column(self, query=queries.get_current_customer_names)
        self.current_custom_descriptions: list = QueryExecution.fetch_values_from_column(self, query=queries.get_current_customs_descriptions)
        self.current_details_by_price: list = QueryExecution.fetch_values_from_column(self, query=queries.get_all_details_by_price)
        self.current_top_detail_by_price: list = QueryExecution.fetch_values_from_column(self, query=queries.get_top_detail_by_price)
        self.current_index: int = 1

    @staticmethod
    def get_current_data_format_string() -> str:
        current_date = datetime.today()
        formatted_date = current_date.strftime('%Y-%m-%d')
        return formatted_date

    @staticmethod
    def get_current_time_format_string() -> str:
        current_time = datetime.now()
        formatted_time = current_time.strftime('%H-%M-%S')
        return formatted_time

    @staticmethod
    def on_table_with_status_selected(table: Treeview, table_name: str) -> tuple[int, [int | None]]:
        selected_row_id = MainApplication.get_selected_row_id(table)
        selected_row_status_state = QueryExecution.get_status_by_id(table_name, selected_row_id)
        result = (selected_row_id, selected_row_status_state)
        return result

    @staticmethod
    def on_other_table_selected(table: Treeview) -> int:
        return MainApplication.get_selected_row_id(table)

    @staticmethod
    def get_selected_row_id(table: Treeview) -> int:
        current_values = MainApplication.get_selection_safety(table)[0]
        return current_values[0]

    @staticmethod
    def get_selection_safety(table: Treeview) -> tuple[list[Any], str]:
        existing_items = set(table.get_children())
        selected_items = table.selection()
        valid_selected = []
        for item_id in selected_items:
            if item_id in existing_items:
                valid_selected.append(item_id)
        if valid_selected:
            selected_id = valid_selected[0]
            try:
                item_data = table.item(selected_id)
                if item_data:
                    values = item_data.get('values', [])
                    return values, selected_id
            except Exception:
                pass
        if existing_items:
            first_item_id = list(existing_items)[0]
            try:
                item_data = table.item(first_item_id)
                if item_data:
                    values = item_data.get('values', [])
                    return values, first_item_id
            except Exception:
                pass
        return [], ""

    @staticmethod
    def create_label_with_entry_field(target_frame: tk.Frame, label_text: str) -> tk.Entry:
        current_frame_label = tk.Label(target_frame, text=label_text)
        current_frame_label.config(foreground='white', background='grey', font=('Helvetica', 12, 'bold'))
        current_frame_label.pack(anchor='w', fill='both', padx=5, pady=5)
        current_frame_entry = tk.Entry(target_frame)
        current_frame_entry.config(width=200, font=('Helvetica', 12, 'bold'))
        current_frame_entry.pack(anchor='w', fill='x', padx=5, pady=5)
        return current_frame_entry

    @staticmethod
    def create_label_with_combobox_selection(target_frame: tk.Frame, label_text: str, values: list[Any]) -> Combobox:
        current_frame_label = tk.Label(target_frame, text=label_text)
        current_frame_label.config(foreground='white', background='grey', font=('Helvetica', 12, 'bold'))
        current_frame_label.pack(anchor='w', padx=5, pady=5)
        current_frame_entry = Combobox(target_frame, values=values, state='readonly', width=200, font=('Helvetica', 12, 'bold'))
        current_frame_entry.current(0)
        current_frame_entry.pack(anchor='w', padx=5, pady=5)
        target_frame.pack(anchor='s', padx=5, pady=5)
        return current_frame_entry

    def create_main_window(self) -> None:
        self.main_window.title(self.application_title)
        self.main_window.geometry("1200x900")
        self.main_window.resizable(width=False, height=False)
        self.main_window.protocol("WM_DELETE_WINDOW", lambda: self.finalize_main_window())
        header_frame = tk.Frame(borderwidth=1, relief='solid', padx=10, pady=10)
        header_frame.config(background='#4D68B3')
        header = tk.Label(header_frame, text='МАГАЗИН АВТОЗАПЧАСТЕЙ')
        header.config(background='#4D68B3', foreground='white', font=('Helvetica', 12, 'bold'))
        header.pack(anchor='center')
        header_frame.pack(anchor='n', fill='x', padx=5, pady=5)
        main_frame = tk.Frame(borderwidth=1, relief='solid', padx=10, pady=10)
        main_frame.config(background='grey')
        self.handling_button = tk.Button(main_frame, text='ПАНЕЛЬ УПРАВЛЕНИЯ', command=lambda: self.open_handling_panel())
        self.handling_button.config(background='green', foreground='white', font=('Helvetica', 12, 'bold'))
        self.handling_button.pack(anchor='ne', padx=5, pady=5)
        details_header = tk.Label(main_frame, text='ДЕТАЛИ В НАЛИЧИИ')
        details_header.config(foreground='white', background='grey', font=('Helvetica', 12, 'bold'))
        details_header.pack(anchor='w', padx=5, pady=5)
        details_search_header = tk.Label(main_frame, text='ПОИСК: ')
        details_search_header.config(foreground='yellow', background='grey', font=('Helvetica', 12, 'bold'))
        details_search_header.pack(anchor='w', padx=5, pady=5, side='left')
        self.details_search_field = tk.Entry(main_frame)
        self.details_search_field.config(width=200, font=('Helvetica', 12, 'bold'), fg='grey', textvariable=self.details_search_user_input)
        self.details_search_field.insert(0, self.search_placeholder_text)
        main_frame.pack(anchor='w', fill='both', padx=5, pady=5)
        for custom in self.current_preview_customs:
            self.current_preview_customs_wrapper.insert_data_object(CustomsListPreviewDataWrapper.CustomDataObject(custom[0], custom[1], custom[2], custom[3]))
        customs_frame_first = tk.Frame(borderwidth=1, relief='solid', padx=10, pady=10)
        customs_frames_first_row: List[tk.Frame] = [tk.Frame(customs_frame_first)] * 3
        self.create_customs_frames(customs_frame_first, customs_frames_first_row)
        customs_frame_first.pack(fill='both', padx=5, pady=5)
        customs_frame_second = tk.Frame(borderwidth=1, relief='solid', padx=10, pady=10)
        customs_frames_second_row: List[tk.Frame] = [tk.Frame(customs_frame_second)] * 3
        self.create_customs_frames(customs_frame_second, customs_frames_second_row)
        customs_frame_second.pack(fill='both', padx=5, pady=5)
        update_button = tk.Button(self.main_window, text='ОБНОВИТЬ')
        update_button.config(background='orange', foreground='white', font=('Helvetica', 12, 'bold'), command=lambda: self.refresh_customs_previews())
        update_button.pack(expand=True, padx=5, pady=5)
        self.details_search_field.bind("<FocusIn>", lambda e: self.on_search_field_focusin(e))
        self.details_search_field.bind("<FocusOut>", lambda e: self.on_search_field_focusout(e))
        self.details_search_field.bind("<Return>", lambda e: self.open_and_configure_details_search_window(e))
        self.details_search_field.pack(anchor='e', padx=5, pady=5, side='right')
        self.refresh_customs_previews()
        self.main_window.mainloop()

    def on_search_field_focusin(self, event):
        event.widget.config(state=tk.NORMAL)
        if self.details_search_field.get() == self.search_placeholder_text:
            self.details_search_field.delete(0, tk.END)
            self.details_search_field.config(fg='black')

    def on_search_field_focusout(self, event):
        event.widget.config(state=tk.NORMAL)
        if self.details_search_field.get() == '':
            self.details_search_field.insert(0, self.search_placeholder_text)
            self.details_search_field.config(fg='grey')

    def on_available_details_entry_field_changed(self, event):
        event.widget.config(state=tk.NORMAL)
        if self.available_details_report_button is None:
            return
        self.available_details_user_input = self.available_details_entry_field.get()
        if self.date_pattern.match(self.available_details_user_input):
            self.available_details_report_button.config(state=tk.NORMAL)
        else:
            self.available_details_report_button.config(state=tk.DISABLED)

    def on_completed_customs_entry_field_changed(self, event):
        event.widget.config(state=tk.NORMAL)
        if self.completed_customs_report_button is None:
            return
        self.completed_customs_first_user_input = self.completed_customs_first_entry_field.get()
        self.completed_customs_second_user_input = self.completed_customs_second_entry_field.get()
        if self.date_pattern.match(self.completed_customs_first_user_input) and self.date_pattern.match(self.completed_customs_second_user_input):
            self.completed_customs_report_button.config(state=tk.NORMAL)
        else:
            self.completed_customs_report_button.config(state=tk.DISABLED)

    def finalize_main_window(self) -> None:
        self.database_connection.close_database(self)
        self.main_window.destroy()

    def finalize_handling_window(self) -> None:
        self.handling_button.config(state=tk.NORMAL)
        self.handling_window.destroy()

    def refresh_customs_previews(self) -> None:
        self.current_preview_customs_wrapper.shuffle_data_list()
        for current_preview_custom_frame in self.preview_customs_label_list:
            chosen_preview_custom: CustomsListPreviewDataWrapper.CustomDataObject = self.current_preview_customs_wrapper.get_data_object()
            if chosen_preview_custom is None:
                return
            current_preview_custom_frame.set_new_values(chosen_preview_custom.description, chosen_preview_custom.customer, chosen_preview_custom.delivery_date,
                                                        chosen_preview_custom.status)

    def refresh_available_customs(self) -> None:
        self.current_preview_customs = QueryExecution.read_query(self, query=queries.get_all_preview_customs)
        self.current_preview_customs_wrapper.data_list.clear()
        for current_preview_customs_frame in self.preview_customs_label_list:
            current_preview_customs_frame.reset()
        if len(self.current_preview_customs) > 0:
            for custom in self.current_preview_customs:
                self.current_preview_customs_wrapper.insert_data_object(CustomsListPreviewDataWrapper.CustomDataObject(custom[0], custom[1], custom[2], custom[3]))

    def refresh_manufacturer_names(self) -> None:
        self.current_manufacturer_names = QueryExecution.fetch_values_from_column(self, queries.get_current_manufacturer_names)

    def refresh_car_model_names(self) -> None:
        self.current_car_model_names = QueryExecution.fetch_values_from_column(self, queries.get_current_car_model_names)

    def refresh_detail_type_names(self) -> None:
        self.current_detail_type_names = QueryExecution.fetch_values_from_column(self, queries.get_current_detail_type_names)

    def refresh_detail_names(self) -> None:
        self.current_detail_names = QueryExecution.fetch_values_from_column(self, queries.get_current_detail_names)

    def refresh_supplier_names(self) -> None:
        self.current_supplier_names = QueryExecution.fetch_values_from_column(self, queries.get_current_supplier_names)

    def refresh_employee_names(self) -> None:
        self.current_employee_names = QueryExecution.fetch_values_from_column(self, queries.get_current_employee_names)

    def refresh_employee_posts(self) -> None:
        self.current_employee_posts = QueryExecution.fetch_values_from_column(self, queries.get_current_employee_posts)

    def refresh_customer_names(self) -> None:
        self.current_customer_names = QueryExecution.fetch_values_from_column(self, queries.get_current_customer_names)

    def refresh_custom_descriptions(self) -> None:
        self.current_custom_descriptions = QueryExecution.fetch_values_from_column(self, queries.get_current_customs_descriptions)

    def refresh_details_by_price(self) -> None:
        self.current_details_by_price = QueryExecution.fetch_values_from_column(self, queries.get_all_details_by_price)

    def refresh_top_detail_by_price(self) -> None:
        self.current_top_detail_by_price = QueryExecution.fetch_values_from_column(self, queries.get_top_detail_by_price)

    def set_manufacturer_row_id(self, value: int) -> None:
        self.selected_manufacturers_row_id = value

    def set_car_models_row_id(self, value: int) -> None:
        self.selected_car_models_row_id = value

    def set_suppliers_row_id(self, value: int) -> None:
        self.selected_suppliers_row_id = value

    def set_employees_row_id(self, value: int) -> None:
        self.selected_employees_row_id = value

    def set_customers_row_id(self, value: int) -> None:
        self.selected_customers_row_id = value

    def set_detail_types_row_id(self, value: int) -> None:
        self.selected_detail_types_row_id = value

    def set_details_row_id(self, value: tuple[int, int]) -> None:
        self.selected_details_row_id = value[0]
        self.available_detail_state.set(True if value[1] == 1 else False)
        self.available_detail_checkbox.setvar("PY_VAR0", value=1 if value[1] == 1 else 0)

    def set_customs_row_id(self, value: tuple[int, int]) -> None:
        self.selected_customs_row_id = value[0]
        self.available_custom_state.set(False if value[1] == 1 else True)
        self.available_custom_checkbox.setvar("PY_VAR1", value=0 if value[1] == 1 else 1)

    def set_sales_row_id(self, value: int) -> None:
        self.selected_sales_row_id = value

    def save_details_report_as_document(self, report_table: Treeview) -> None:
        try:
            document = Document()
            for section in document.sections:
                section.left_margin = Cm(0.5)
                section.right_margin = Cm(0.5)
                section.top_margin = Cm(1)
                section.bottom_margin = Cm(1)
                section.orientation = 0
            title = document.add_heading(f'Отчет по деталям в наличии на {self.available_details_report_date}', 0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            document.add_paragraph()
            report_table_columns = report_table["columns"]
            columns = ('#', 'Название детали', 'Тип детали', 'Модель автомобиля', 'Поставщик', 'Гарантия (лет)', 'Цена (руб.)', 'Состояние')
            report_table_data = []
            for child in report_table.get_children():
                values = report_table.item(child)["values"]
                report_table_data.append(values)
            document_table = document.add_table(rows=1, cols=len(report_table_columns))
            document_table.style = 'Table Grid'
            header_cells = document_table.rows[0].cells
            for i, column in enumerate(columns):
                header_cells[i].text = column
                header_cells[i].paragraphs[0].runs[0].bold = True
                header_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            for row_data in report_table_data:
                row_cells = document_table.add_row().cells
                for i, cell_value in enumerate(row_data):
                    row_cells[i].text = str(cell_value)
                    row_cells[i].alignment = WD_ALIGN_PARAGRAPH.CENTER
            document.add_paragraph()
            stats = document.add_paragraph()
            stats.add_run(f'ВСЕГО ДЕТАЛЕЙ В НАЛИЧИИ: {self.available_details_amount}\n').bold = True
            info = document.add_paragraph()
            saving_time = self.get_current_time_format_string()
            info.add_run(f'ОТЧЕТ СОЗДАН {self.get_current_data_format_string()}-{saving_time}.').italic = True
            path_to_save = path.dirname(__file__) + '\\ОТЧЕТЫ\\ДЕТАЛИ\\' + f'Отчет по деталям на {self.available_details_report_date}-{saving_time}.docx'
            document.save(path_to_save)
            messagebox.showinfo('INFO', f'Файл сохранён как: Отчет по деталям на {self.available_details_report_date}-{saving_time}.docx')
        except Exception as e:
            messagebox.showerror('ERROR', f'Ошибка при экспорте: {e}')

    def save_customs_report_as_document(self, report_table: Treeview) -> None:
        try:
            document = Document()
            for section in document.sections:
                section.left_margin = Cm(0.5)
                section.right_margin = Cm(0.5)
                section.top_margin = Cm(1)
                section.bottom_margin = Cm(1)
                section.orientation = 0
            title = document.add_heading(f'Отчет по выполненным заказам на период с {self.completed_customs_report_first_date} по {self.completed_customs_report_second_date}', 0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            document.add_paragraph()
            report_table_columns = report_table["columns"]
            columns = ('#', 'Дата оформления', 'Дата выполнения', 'Описание', 'Кто выполнил заказ', 'Заказчик', 'Состояние', 'Всего деталей в заказе', 'Детали заказа', 'Выручка за выполнение')
            report_table_data = []
            for child in report_table.get_children():
                values = report_table.item(child)["values"]
                report_table_data.append(values)
            document_table = document.add_table(rows=1, cols=len(report_table_columns))
            document_table.style = 'Table Grid'
            header_cells = document_table.rows[0].cells
            for i, column in enumerate(columns):
                header_cells[i].text = column
                header_cells[i].paragraphs[0].runs[0].bold = True
                header_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            for row_data in report_table_data:
                row_cells = document_table.add_row().cells
                for i, cell_value in enumerate(row_data):
                    row_cells[i].text = str(cell_value)
                    row_cells[i].alignment = WD_ALIGN_PARAGRAPH.CENTER
            document.add_paragraph()
            stats = document.add_paragraph()
            stats.add_run(f'ВСЕГО ВЫПОЛНЕННЫХ ЗАКАЗОВ: {self.completed_customs_amount}\n').bold = True
            stats.add_run(f'СУММАРНАЯ ВЫРУЧКА: {self.completed_customs_total_earnings[0]:.2F} ₽\n').bold = True
            info = document.add_paragraph()
            saving_time = self.get_current_time_format_string()
            info.add_run(f'ОТЧЕТ СОЗДАН {self.get_current_data_format_string()}-{saving_time}.').italic = True
            path_to_save = (path.dirname(__file__) + '\\ОТЧЕТЫ\\ЗАКАЗЫ\\'
                            + f'Отчет по заказам на период с {self.completed_customs_report_first_date}-{saving_time} по {self.completed_customs_report_second_date}-{saving_time}.docx')
            document.save(path_to_save)
            messagebox.showinfo('INFO', f'Файл сохранён как: Отчет по заказам на период с {self.completed_customs_report_first_date}-{saving_time}'
                                + f'по {self.completed_customs_report_second_date}-{saving_time}.docx')
        except Exception as e:
            messagebox.showerror('ERROR', f'Ошибка при экспорте: {e}')

    def open_handling_panel(self) -> None:
        self.handling_window = tk.Tk()
        self.tab_control: Notebook = Notebook(self.handling_window)
        self.handling_window.title("Панель управления / РГЗ УД")
        self.handling_window.geometry("1400x800")
        self.handling_window.resizable(width=False, height=False)
        self.configure_handling_panel()
        self.handling_button.config(state=tk.DISABLED)
        self.handling_window.mainloop()

    def open_available_details_report_window(self) -> None:
        if not self.date_pattern.match(self.available_details_user_input) or self.available_details_entry_field.get() != self.available_details_user_input:
            messagebox.showwarning('WARNING', 'Ввод не соответствует необходимому: (ГГГГ-ММ-ДД)!')
            return
        self.available_details_report_date = self.available_details_user_input
        self.available_details_report_window = tk.Tk()
        self.available_details_report_window.title('Магазин автозапчастей -> Отчет по деталям')
        self.available_details_report_window.geometry("1200x800")
        self.available_details_report_window.resizable(width=False, height=False)
        available_details_report_window_header = tk.Frame(self.available_details_report_window, borderwidth=1, relief='solid', padx=10, pady=10)
        available_details_report_window_header.config(background='#4D68B3')
        available_details_report_header = tk.Label(available_details_report_window_header, text='ОТЧЕТ ПО ДОСТУПНЫМ ДЕТАЛЯМ')
        available_details_report_header.config(background='#4D68B3', foreground='white', font=('Helvetica', 12, 'bold'))
        available_details_report_header.pack(anchor='center')
        available_details_report_window_header.pack(anchor='n', fill='x', padx=5, pady=5)
        available_details_report_date_frame = tk.Frame(self.available_details_report_window, borderwidth=1, relief='solid')
        available_details_report_date_frame.config(background='grey')
        available_details_report_current_date = tk.Label(available_details_report_date_frame, text=f'ДАТА ФОРМИРОВАНИЯ: {self.available_details_report_date}')
        available_details_report_current_date.config(background='grey', foreground='white', font=('Helvetica', 12, 'bold'))
        available_details_report_current_date.pack(anchor='n', padx=5, pady=5)
        available_details_report_date_frame.pack(anchor='n', fill='x', padx=5, pady=5)
        available_details_report_table = Treeview(self.available_details_report_window)
        available_details_report_table.pack(expand=True, fill='both', padx=5, pady=5)
        columns = ('id', 'detail_name', 'detail_type_name', 'car_model_name', 'supplier_name', 'warranty', 'price', 'status')
        available_details_report_table.config(columns=columns)
        available_details_report_table.config(show='headings')
        available_details_report_table.heading('id', text='#')
        available_details_report_table.heading('detail_name', text='Название детали')
        available_details_report_table.heading('detail_type_name', text='Тип детали')
        available_details_report_table.heading('car_model_name', text='Модель автомобиля')
        available_details_report_table.heading('supplier_name', text='Поставщик')
        available_details_report_table.heading('warranty', text='Гарантия (лет)')
        available_details_report_table.heading('price', text='Цена (руб.)')
        available_details_report_table.heading('status', text='Состояние')
        available_details_report_table.column('id', width=40)
        available_details_report_table.column('warranty', width=100)
        available_details_report_table.column('price', width=100)
        available_details_report_table.delete(*available_details_report_table.get_children())
        if self.connection is not None:
            available_details_report = QueryExecution.read_query(self, query=queries.get_all_available_details)
            self.available_details_amount = len(available_details_report)
            for available_detail in available_details_report:
                available_details_report_table.insert('', 'end', values=available_detail)
            items = available_details_report_table.get_children()
            for item in items:
                current_values = available_details_report_table.item(item)['values']
                db_id = current_values[0]
                price_value = current_values[6]
                if current_values is not None:
                    try:
                        if price_value is not None:
                            price_value_float_repr = float(price_value)
                            formatted_price_value = f'{price_value_float_repr:.2f} ₽'.replace(',', ' ')
                        else:
                            formatted_price_value = '0.00 ₽'
                    except (ValueError, TypeError):
                        formatted_price_value = str(price_value) if price_value is not None else '0.00 ₽'
                    new_values = (db_id, current_values[1], current_values[2], current_values[3], current_values[4], current_values[5], formatted_price_value, current_values[7])
                    available_details_report_table.item(item, values=new_values)
            available_details_count_label = tk.Label(self.available_details_report_window, text=f'ВСЕГО ДЕТАЛЕЙ В НАЛИЧИИ: {self.available_details_amount}', font=('Helvetica', 16, 'bold'), fg='green')
            available_details_count_label.pack(anchor='n', padx=5, pady=5)
            available_details_save_document_button = tk.Button(self.available_details_report_window, text='СОХРАНИТЬ В ДОКУМЕНТ',
                                                               command=lambda: self.save_details_report_as_document(available_details_report_table))
            available_details_save_document_button.config(background='green', foreground='white', font=('Helvetica', 12, 'bold'))
            available_details_save_document_button.pack(anchor='s', padx=5, pady=5)

    def open_completed_customs_report_window(self) -> None:
        if self.completed_customs_first_entry_field.get() != self.completed_customs_first_user_input or self.completed_customs_second_entry_field.get() != self.completed_customs_second_user_input:
            messagebox.showwarning('WARNING', 'Ввод не соответствует необходимому: (ГГГГ-ММ-ДД)!')
            return
        if not self.date_pattern.match(self.completed_customs_first_user_input) or not self.date_pattern.match(self.completed_customs_second_user_input):
            messagebox.showwarning('WARNING', 'Ввод не соответствует необходимому: (ГГГГ-ММ-ДД)!')
            return
        self.completed_customs_report_first_date = self.completed_customs_first_user_input
        self.completed_customs_report_second_date = self.completed_customs_second_user_input
        self.completed_customs_report_window = tk.Tk()
        self.completed_customs_report_window.title('Магазин автозапчастей -> Отчет по выполненным работам')
        self.completed_customs_report_window.geometry('1600x800')
        self.completed_customs_report_window.resizable(width=False, height=False)
        completed_customs_report_window_header = tk.Frame(self.completed_customs_report_window, borderwidth=1, relief='solid', padx=10, pady=10)
        completed_customs_report_window_header.config(background='#4D68B3')
        completed_customs_report_header = tk.Label(completed_customs_report_window_header, text='ОТЧЕТ ПО ВЫПОЛНЕННЫМ РАБОТАМ')
        completed_customs_report_header.config(background='#4D68B3', foreground='white', font=('Helvetica', 12, 'bold'))
        completed_customs_report_header.pack(anchor='center')
        completed_customs_report_window_header.pack(anchor='n', fill='x', padx=5, pady=5)
        completed_customs_report_date_frame = tk.Frame(self.completed_customs_report_window, borderwidth=1, relief='solid')
        completed_customs_report_date_frame.config(background='grey')
        completed_customs_report_chosen_period = tk.Label(completed_customs_report_date_frame,
                                                          text=f'ВЫПОЛНЕНИЕ В ПЕРИОД: С {self.completed_customs_first_user_input} ПО {self.completed_customs_second_user_input}')
        completed_customs_report_chosen_period.config(background='grey', foreground='white', font=('Helvetica', 12, 'bold'))
        completed_customs_report_chosen_period.pack(anchor='n', padx=5, pady=5)
        completed_customs_report_date_frame.pack(anchor='n', fill='x', padx=5, pady=5)
        completed_customs_report_table = Treeview(self.completed_customs_report_window)
        completed_customs_report_table.pack(expand=True, fill='both', padx=5, pady=5)
        columns = ('id', 'date_of_delivery', 'date_of_completion', 'description', 'employee_name', 'customer_name', 'status', 'total_quantity', 'detail_names', 'total_earning')
        completed_customs_report_table.config(columns=columns)
        completed_customs_report_table.config(show='headings')
        completed_customs_report_table.heading('id', text='#')
        completed_customs_report_table.heading('date_of_delivery', text='Дата оформления')
        completed_customs_report_table.heading('date_of_completion', text='Дата выполнения')
        completed_customs_report_table.heading('description', text='Описание')
        completed_customs_report_table.heading('employee_name', text='Кто выполнил заказ')
        completed_customs_report_table.heading('customer_name', text='Заказчик')
        completed_customs_report_table.heading('status', text='Состояние')
        completed_customs_report_table.heading('total_quantity', text='Кол-во деталей в заказе')
        completed_customs_report_table.heading('detail_names', text='Названия деталей')
        completed_customs_report_table.heading('total_earning', text='Суммарная выручка')
        completed_customs_report_table.column('id', width=40)
        completed_customs_report_table.column('date_of_delivery', width=100)
        completed_customs_report_table.column('date_of_completion', width=100)
        completed_customs_report_table.column('status', width=100)
        completed_customs_report_table.delete(*completed_customs_report_table.get_children())
        if self.connection is not None:
            completed_customs_report = QueryExecution.read_query(self, query=queries.get_all_customs_by_period(self.completed_customs_first_user_input, self.completed_customs_second_user_input))
            self.completed_customs_amount = len(completed_customs_report)
            for completed_custom in completed_customs_report:
                completed_customs_report_table.insert('', 'end', values=completed_custom)
            items = completed_customs_report_table.get_children()
            for item in items:
                current_values = completed_customs_report_table.item(item)['values']
                db_id = current_values[0]
                earning_value = current_values[9]
                if current_values is not None:
                    try:
                        if earning_value is not None:
                            earning_value_float_repr = float(earning_value)
                            formatted_earning_value = f'{earning_value_float_repr:.2F} ₽'.replace(',', ' ')
                        else:
                            formatted_earning_value = '0.00 ₽'
                    except (ValueError, TypeError):
                        formatted_earning_value = str(earning_value) if earning_value is not None else '0.00 ₽'
                    new_values = (db_id, current_values[1], current_values[2], current_values[3], current_values[4], current_values[5], current_values[6], current_values[7], current_values[8],
                                  formatted_earning_value)
                    completed_customs_report_table.item(item, values=new_values)
            completed_customs_count_label = tk.Label(self.completed_customs_report_window, text=f'ВСЕГО ВЫПОЛНЕННЫХ ЗАКАЗОВ: {self.completed_customs_amount}', font=('Helvetica', 16, 'bold'),
                                                     fg='green')
            completed_customs_count_label.pack(anchor='w', padx=5, pady=5, side='left')
            self.completed_customs_total_earnings = QueryExecution.read_query(self, query=queries.get_total_earnings_by_period(self.completed_customs_first_user_input,
                                                                                                                               self.completed_customs_second_user_input))[0]
            completed_customs_total_earnings = tk.Label(self.completed_customs_report_window, text=f'СУММАРНАЯ ВЫРУЧКА: {self.completed_customs_total_earnings[0]:.2F} ₽'.replace(',', ' '),
                                                        font=('Helvetica', 16, 'bold'), fg='orange')
            completed_customs_total_earnings.pack(anchor='w', padx=5, pady=5, side='left')
            completed_customs_save_document_button = tk.Button(self.completed_customs_report_window, text='СОХРАНИТЬ В ДОКУМЕНТ',
                                                               command=lambda: self.save_customs_report_as_document(completed_customs_report_table))
            completed_customs_save_document_button.config(background='green', foreground='white', font=('Helvetica', 12, 'bold'))
            completed_customs_save_document_button.pack(anchor='s', padx=5, pady=5)

    def create_customs_frames(self, parent_frame: tk.Frame, frames_array: list[tk.Frame]) -> None:
        for _ in frames_array:
            current_frame = tk.Frame(parent_frame, borderwidth=2, relief='solid', padx=10, pady=10)
            current_frame_no = tk.Label(current_frame, text=f'#{self.current_index}')
            current_frame_no.pack(anchor='nw', padx=5, pady=5)
            current_frame_photo = tk.Frame(current_frame, width=340, height=120, background='grey')
            current_frame_photo_desc = tk.Label(current_frame_photo, text=f'ФОТО ЗАКАЗА №{self.current_index}', background='grey', font=('Helvetica', 12, 'bold'), width=33, height=5)
            current_frame_photo_desc.pack(padx=5, pady=5)
            current_frame_photo.pack(expand=True, anchor='center', padx=2, pady=2)
            current_custom_desc = tk.Label(current_frame, text=f'ОПИСАНИЕ: ОТСУТСТВУЕТ')
            current_custom_desc.pack(anchor='w', padx=1, pady=1)
            current_custom_customer = tk.Label(current_frame, text=f'ЗАКАЗЧИК: ОТСУТСТВУЕТ')
            current_custom_customer.pack(anchor='w', padx=1, pady=1)
            current_custom_date = tk.Label(current_frame, text=f'ДАТА ЗАКАЗА: ОТСУТСТВУЕТ')
            current_custom_date.pack(anchor='w', padx=1, pady=1)
            current_custom_status = tk.Label(current_frame, text=f'СТАТУС: ОТСУТСТВУЕТ')
            current_custom_status.pack(anchor='w', padx=1, pady=1)
            self.preview_customs_label_list.append(PreviewCustomLabelsDataWrapper(current_custom_desc, current_custom_customer, current_custom_date, current_custom_status))
            self.current_index += 1
            current_frame.pack(padx=5, pady=5, side='left')

    def initialize_tab_on_handling_panel(self, tab_text: str, header_text: str, behaviour: Type[BehaviourInterface]) -> None:
        if not isinstance(behaviour, type):
            raise TypeError('Ожидается класс, а не экземпляр!')
        current_tab = tk.Frame(self.tab_control)
        self.tab_control.add(current_tab, text=tab_text)
        current_tab_header_frame = tk.Frame(current_tab, borderwidth=1, relief='solid', padx=10, pady=10)
        current_tab_header_frame.config(background='#4D68B3')
        current_tab_header_label = tk.Label(current_tab_header_frame, text=header_text)
        current_tab_header_label.config(background='#4D68B3', foreground='white', font=('Helvetica', 12, 'bold'))
        current_tab_header_label.pack(anchor='center')
        current_tab_header_frame.pack(anchor='n', fill='x', padx=5, pady=5)
        current_tab_table = Treeview(current_tab)
        current_tab_table.pack(expand=True, fill='both', padx=5, pady=5)
        update_current_table = tk.Button(current_tab, text='ОБНОВИТЬ', command=lambda: behaviour.update_table(self, current_tab_table))
        update_current_table.config(background='orange', foreground='white', font=('Helvetica', 12, 'bold'))
        update_current_table.pack(expand=True, padx=5, pady=5, side='left')
        insert_current_table = tk.Button(current_tab, text='ДОБАВИТЬ', command=lambda: behaviour.insert_into_table(self, current_tab_table))
        insert_current_table.config(background='green', foreground='white', font=('Helvetica', 12, 'bold'))
        insert_current_table.pack(expand=True, padx=5, pady=5, side='left')
        delete_current_table = tk.Button(current_tab, text='УДАЛИТЬ', command=lambda: behaviour.delete_from_table(self, current_tab_table))
        delete_current_table.config(background='red', foreground='white', font=('Helvetica', 12, 'bold'))
        delete_current_table.pack(expand=True, padx=5, pady=5, side='left')
        if behaviour is CustomsTableBehaviour:
            self.available_custom_checkbox = tk.Checkbutton(current_tab, variable=self.available_custom_state, text='ВЫПОЛНЕН', font=('Helvetica', 12, 'bold'),
                                                            command=lambda: CustomsTableBehaviour.on_available_custom_checked(self, current_tab_table))
            self.available_custom_checkbox.pack(expand=True, padx=5, pady=5, side='left')
        elif behaviour is DetailsTableBehaviour:
            self.available_detail_checkbox = tk.Checkbutton(current_tab, variable=self.available_detail_state, text='В НАЛИЧИИ', font=('Helvetica', 12, 'bold'),
                                                            command=lambda: DetailsTableBehaviour.on_available_detail_checked(self, current_tab_table))
            self.available_detail_checkbox.pack(expand=True, padx=5, pady=5, side='left')
        self.handling_window.protocol("WM_DELETE_WINDOW", lambda: self.finalize_handling_window())
        behaviour.update_table(self, current_tab_table)

    def create_insertion_button(self, target_frame: tk.Frame, behaviour: Type[BehaviourInterface], target_table: Treeview, wrapper: Type[DataWrapperInterface]) -> None:
        insertion_button = tk.Button(target_frame, text='ДОБАВИТЬ', command=lambda: behaviour.try_insert_values_into_table(self, target_table, wrapper))
        insertion_button.pack(expand=True, padx=5, pady=5, side='left')

    def open_and_configure_details_search_window(self, event) -> None:
        event.widget.config(state=tk.NORMAL)
        self.details_search_user_input = self.details_search_field.get()
        if self.details_search_user_input == '':
            messagebox.showwarning('WARNING', 'Введите слово для поиска!')
            return
        if len(QueryExecution.read_query(self, query=queries.get_all_details_by_search_input(self.details_search_user_input))) == 0:
            messagebox.showwarning('WARNING', 'По указанному запросу деталей не найдено!')
            return
        self.details_search_result_window = tk.Tk()
        self.details_search_result_window.title('Магазин автозапчастей -> Поиск деталей')
        self.details_search_result_window.geometry('1200x400')
        self.details_search_result_window.resizable(width=False, height=False)
        details_search_window_header = tk.Frame(self.details_search_result_window, borderwidth=1, relief='solid', padx=10, pady=10)
        details_search_window_header.config(background='#4D68B3')
        details_search_header_label = tk.Label(details_search_window_header, text='ПОИСК ДЕТАЛЕЙ')
        details_search_header_label.config(background='#4D68B3', foreground='white', font=('Helvetica', 12, 'bold'))
        details_search_header_label.pack(anchor='center')
        details_search_window_header.pack(anchor='n', fill='x', padx=5, pady=5)
        details_search_table = Treeview(self.details_search_result_window)
        details_search_table.pack(expand=True, fill='both', padx=5, pady=5)
        columns = ('id', 'detail_name', 'detail_type_name', 'car_model_name', 'supplier_name', 'warranty', 'price', 'status')
        details_search_table.config(columns=columns)
        details_search_table.config(show='headings')
        details_search_table.heading('id', text='#')
        details_search_table.heading('detail_name', text='Название детали')
        details_search_table.heading('detail_type_name', text='Тип детали')
        details_search_table.heading('car_model_name', text='Модель автомобиля')
        details_search_table.heading('supplier_name', text='Поставщик')
        details_search_table.heading('warranty', text='Гарантия (лет)')
        details_search_table.heading('price', text='Цена (руб.)')
        details_search_table.heading('status', text='Состояние')
        details_search_table.column('id', width=40)
        details_search_table.column('warranty', width=100)
        details_search_table.column('price', width=100)
        details_search_table.delete(*details_search_table.get_children())
        if self.connection is not None:
            details_by_search_input = QueryExecution.read_query(self, query=queries.get_all_details_by_search_input(self.details_search_user_input))
            for found_detail in details_by_search_input:
                details_search_table.insert('', 'end', values=found_detail)
            items = details_search_table.get_children()
            for item in items:
                current_values = details_search_table.item(item)['values']
                db_id = current_values[0]
                if current_values is not None:
                    new_values = (db_id, *current_values[1:])
                    details_search_table.item(item, values=new_values)
            details_search_count_label = tk.Label(self.details_search_result_window, text=f'НАЙДЕНО СОВПАДЕНИЙ: {len(details_by_search_input)}', font=('Helvetica', 16, 'bold'), fg='green')
            details_search_count_label.pack(anchor='n', padx=5, pady=5)
        self.details_search_result_window.mainloop()

    def configure_handling_panel(self) -> None:
        self.tab_control = Notebook(self.handling_window)
        self.initialize_tab_on_handling_panel('Заказы', 'ЗАКАЗЫ', CustomsTableBehaviour)
        self.initialize_tab_on_handling_panel('Продажи в заказе', 'ПРОДАЖИ В ЗАКАЗЕ', SalesTableBehaviour)
        self.initialize_tab_on_handling_panel('Модели авто', 'МОДЕЛИ АВТО', CarModelsTableBehaviour)
        self.initialize_tab_on_handling_panel('Детали', 'ДЕТАЛИ', DetailsTableBehaviour)
        self.initialize_tab_details_by_price_panel()
        self.initialize_tab_top_detail_by_price_panel()
        self.initialize_tab_on_handling_panel('Заказчики', 'ЗАКАЗЧИКИ', CustomersTableBehaviour)
        self.initialize_tab_on_handling_panel('Сотрудники', 'СОТРУДНИКИ', EmployeesTableBehaviour)
        self.initialize_tab_on_handling_panel('Поставщики', 'ПОСТАВЩИКИ', SuppliersTableBehaviour)
        self.initialize_tab_on_handling_panel('Типы деталей', 'ТИПЫ ДЕТАЛЕЙ', DetailTypesTableBehaviour)
        self.initialize_tab_on_handling_panel('Производители', 'ПРОИЗВОДИТЕЛИ', ManufacturersTableBehaviour)
        self.configure_reports_panel(self.tab_control, 'Отчеты', 'ОТЧЕТЫ')

    def initialize_tab_details_by_price_panel(self):
        tab = tk.Frame(self.tab_control)
        self.tab_control.add(tab, text='Детали - по цене')
        current_tab_header_frame = tk.Frame(tab, borderwidth=1, relief='solid', padx=10, pady=10)
        current_tab_header_frame.config(background='#4D68B3')
        current_tab_header_label = tk.Label(current_tab_header_frame, text='ДЕТАЛИ - ПО ЦЕНЕ')
        current_tab_header_label.config(background='#4D68B3', foreground='white', font=('Helvetica', 12, 'bold'))
        current_tab_header_label.pack(anchor='center')
        current_tab_header_frame.pack(anchor='n', fill='x', padx=5, pady=5)
        current_tab_table = Treeview(tab)
        current_tab_table.pack(expand=True, fill='both', padx=5, pady=5)
        columns = ('id', 'detail_name', 'detail_type_name', 'price')
        current_tab_table.config(columns=columns)
        current_tab_table.config(show='headings')
        current_tab_table.heading('id', text='#')
        current_tab_table.heading('detail_name', text='Название детали')
        current_tab_table.heading('detail_type_name', text='Тип детали')
        current_tab_table.heading('price', text='Цена (руб.)')
        current_tab_table.column('id', width=40)
        current_tab_table.column('price', width=100)
        current_tab_table.delete(*current_tab_table.get_children())
        if self.connection is not None:
            details = QueryExecution.read_query(self, query=queries.get_all_details_by_price)
            for detail in details:
                current_tab_table.insert('', 'end', values=detail)
            items = current_tab_table.get_children()
            for item in items:
                current_values = current_tab_table.item(item)['values']
                db_id = current_values[0]
                price_value = current_values[3]
                if current_values is not None:
                    try:
                        if price_value is not None:
                            price_value_float_repr = float(price_value)
                            formatted_price_value = f'{price_value_float_repr:.2f} ₽'.replace(',', ' ')
                        else:
                            formatted_price_value = '0.00 ₽'
                    except (ValueError, TypeError):
                        formatted_price_value = str(price_value) if price_value is not None else '0.00 ₽'
                    new_values = (db_id, current_values[1], current_values[2], formatted_price_value)
                    current_tab_table.item(item, values=new_values)

    def initialize_tab_top_detail_by_price_panel(self):
        tab = tk.Frame(self.tab_control)
        self.tab_control.add(tab, text='Детали - самая дорогая')
        current_tab_header_frame = tk.Frame(tab, borderwidth=1, relief='solid', padx=10, pady=10)
        current_tab_header_frame.config(background='#4D68B3')
        current_tab_header_label = tk.Label(current_tab_header_frame, text='ДЕТАЛИ - САМАЯ ДОРОГАЯ')
        current_tab_header_label.config(background='#4D68B3', foreground='white', font=('Helvetica', 12, 'bold'))
        current_tab_header_label.pack(anchor='center')
        current_tab_header_frame.pack(anchor='n', fill='x', padx=5, pady=5)
        current_tab_table = Treeview(tab)
        current_tab_table.pack(expand=True, fill='both', padx=5, pady=5)
        columns = ('id', 'detail_name', 'detail_type_name', 'price')
        current_tab_table.config(columns=columns)
        current_tab_table.config(show='headings')
        current_tab_table.heading('id', text='#')
        current_tab_table.heading('detail_name', text='Название детали')
        current_tab_table.heading('detail_type_name', text='Тип детали')
        current_tab_table.heading('price', text='Цена (руб.)')
        current_tab_table.column('id', width=40)
        current_tab_table.column('price', width=100)
        current_tab_table.delete(*current_tab_table.get_children())
        if self.connection is not None:
            details = QueryExecution.read_query(self, query=queries.get_top_detail_by_price)
            for detail in details:
                current_tab_table.insert('', 'end', values=detail)
            items = current_tab_table.get_children()
            for item in items:
                current_values = current_tab_table.item(item)['values']
                db_id = current_values[0]
                price_value = current_values[3]
                if current_values is not None:
                    try:
                        if price_value is not None:
                            price_value_float_repr = float(price_value)
                            formatted_price_value = f'{price_value_float_repr:.2f} ₽'.replace(',', ' ')
                        else:
                            formatted_price_value = '0.00 ₽'
                    except (ValueError, TypeError):
                        formatted_price_value = str(price_value) if price_value is not None else '0.00 ₽'
                    new_values = (db_id, current_values[1], current_values[2], formatted_price_value)
                    current_tab_table.item(item, values=new_values)

    def configure_reports_panel(self, parent_tab: Notebook, tab_text: str, header_text: str) -> None:
        tab_reports = tk.Frame(parent_tab)
        parent_tab.add(tab_reports, text=tab_text)
        reports_header_frame = tk.Frame(tab_reports, borderwidth=1, relief='solid', padx=10, pady=10)
        reports_header_frame.config(background='#4D68B3')
        reports_header_frame_label = tk.Label(reports_header_frame, text=header_text)
        reports_header_frame_label.config(background='#4D68B3', foreground='white', font=('Helvetica', 12, 'bold'))
        reports_header_frame_label.pack(anchor='center')
        reports_header_frame.pack(anchor='n', fill='x', padx=5, pady=5)
        available_details_report_frame = tk.Frame(tab_reports, borderwidth=1, relief='solid')
        available_details_report_label = tk.Label(available_details_report_frame, text='Отчет по доступным деталям')
        available_details_report_label.config(foreground='black', font=('Helvetica', 14, 'bold'))
        available_details_report_label.pack(anchor='w', padx=5, pady=5)
        available_details_report_description = tk.Label(available_details_report_frame, text='Показывает все детали \'В НАЛИЧИИ\' на выбранную дату')
        available_details_report_description.config(foreground='grey', font=('Helvetica', 12, 'bold'))
        available_details_report_description.pack(anchor='w', padx=5, pady=5)
        available_details_report_entry_field_hint = tk.Label(available_details_report_frame, text='ВВЕДИТЕ ДАТУ ДЛЯ ФОРМИРОВАНИЯ ОТЧЕТА (ГГГГ-ММ-ДД): ')
        available_details_report_entry_field_hint.config(foreground='black', font=('Helvetica', 10, 'bold'))
        available_details_report_entry_field_hint.pack(anchor='w', padx=5, pady=5)
        self.available_details_entry_field = tk.Entry(available_details_report_frame, textvariable=self.available_details_user_input)
        self.available_details_entry_field.config(font=('Helvetica', 12, 'bold'))
        self.available_details_entry_field.bind("<Key>", lambda e: self.on_available_details_entry_field_changed(e))
        self.available_details_entry_field.pack(anchor='w', padx=5, pady=5)
        self.available_details_report_button = tk.Button(available_details_report_frame, text='СФОРМИРОВАТЬ ОТЧЕТ', command=lambda: self.open_available_details_report_window())
        self.available_details_report_button.config(background='blue', foreground='white', font=('Helvetica', 12, 'bold'), state=tk.DISABLED)
        self.available_details_report_button.pack(anchor='w', padx=5, pady=5)
        available_details_report_frame.pack(expand=True, padx=5, pady=5, fill='both')
        completed_customs_report_frame = tk.Frame(tab_reports, borderwidth=1, relief='solid')
        completed_customs_report_label = tk.Label(completed_customs_report_frame, text='Отчет по выполненным заказам')
        completed_customs_report_label.config(foreground='black', font=('Helvetica', 14, 'bold'))
        completed_customs_report_label.pack(anchor='w', padx=5, pady=5)
        completed_customs_report_description = tk.Label(completed_customs_report_frame, text='Показывает все продажи за выбранный период')
        completed_customs_report_description.config(foreground='grey', font=('Helvetica', 12, 'bold'))
        completed_customs_report_description.pack(anchor='w', padx=5, pady=5)
        completed_customs_report_entry_field_first_hint = tk.Label(completed_customs_report_frame, text='ВВЕДИТЕ НАЧАЛЬНУЮ ДАТУ ДЛЯ СОЗДАНИЯ ОТЧЕТА (ГГГГ-ММ-ДД): ')
        completed_customs_report_entry_field_first_hint.config(foreground='black', font=('Helvetica', 10, 'bold'))
        completed_customs_report_entry_field_first_hint.pack(anchor='w', padx=5, pady=5)
        self.completed_customs_first_entry_field = tk.Entry(completed_customs_report_frame)
        self.completed_customs_first_entry_field.config(font=('Helvetica', 12, 'bold'), textvariable=self.completed_customs_first_user_input)
        self.completed_customs_first_entry_field.bind("<Key>", lambda e: self.on_completed_customs_entry_field_changed(e))
        self.completed_customs_first_entry_field.pack(anchor='w', padx=5, pady=5)
        completed_customs_report_entry_field_second_hint = tk.Label(completed_customs_report_frame, text='ВВЕДИТЕ КОНЕЧНУЮ ДАТУ ДЛЯ СОЗДАНИЯ ОТЧЕТА (ГГГГ-ММ-ДД): ')
        completed_customs_report_entry_field_second_hint.config(foreground='black', font=('Helvetica', 10, 'bold'))
        completed_customs_report_entry_field_second_hint.pack(anchor='w', padx=5, pady=5)
        self.completed_customs_second_entry_field = tk.Entry(completed_customs_report_frame)
        self.completed_customs_second_entry_field.config(font=('Helvetica', 12, 'bold'), textvariable=self.completed_customs_second_user_input)
        self.completed_customs_second_entry_field.bind("<Key>", lambda e: self.on_completed_customs_entry_field_changed(e))
        self.completed_customs_second_entry_field.pack(anchor='w', padx=5, pady=5)
        self.completed_customs_report_button = tk.Button(completed_customs_report_frame, text='СФОРМИРОВАТЬ ОТЧЕТ', command=lambda: self.open_completed_customs_report_window())
        self.completed_customs_report_button.config(background='green', foreground='white', font=('Helvetica', 12, 'bold'), state=tk.DISABLED)
        self.completed_customs_report_button.pack(anchor='w', padx=5, pady=5)
        completed_customs_report_frame.pack(expand=True, padx=5, pady=5, fill='both')
        parent_tab.pack(expand=True, fill='both')

    def configure_manufacturers_panel(self, table: Treeview) -> None:
        manufacturers_frame = tk.Frame(self.insert_manufacturers_window)
        manufacturers_frame.config(background='grey')
        manufacturers_name_entry = self.create_label_with_entry_field(manufacturers_frame, 'НАЗВАНИЕ ПРОИЗВОДИТЕЛЯ: ')
        manufacturers_country_combobox = self.create_label_with_combobox_selection(manufacturers_frame, 'СТРАНА ПРОИЗВОДИТЕЛЯ: ', self.countries)
        manufacturers_data_wrapper = ManufacturersDataWrapper(manufacturers_name_entry, manufacturers_country_combobox)
        self.create_insertion_button(manufacturers_frame, ManufacturersTableBehaviour, table, manufacturers_data_wrapper)
        manufacturers_frame.pack(anchor='s', padx=5, pady=5)

    def configure_car_models_panel(self, table: Treeview) -> None:
        car_models_frame = tk.Frame(self.insert_car_models_window)
        car_models_frame.config(background='grey')
        car_model_name_entry = self.create_label_with_entry_field(car_models_frame, 'НАЗВАНИЕ МОДЕЛИ: ')
        car_model_manufacturer_selection = self.create_label_with_combobox_selection(car_models_frame, 'ПРОИЗВОДИТЕЛЬ: ', self.current_manufacturer_names)
        car_model_release_date_entry = self.create_label_with_entry_field(car_models_frame, 'ДАТА ВЫПУСКА (ГГГГ-ММ-ДД): ')
        car_models_data_wrapper = CarModelsDataWrapper(car_model_name_entry, car_model_manufacturer_selection, car_model_release_date_entry)
        self.create_insertion_button(car_models_frame, CarModelsTableBehaviour, table, car_models_data_wrapper)
        car_models_frame.pack(anchor='s', padx=5, pady=5)

    def configure_suppliers_window(self, table: Treeview) -> None:
        suppliers_frame = tk.Frame(self.insert_suppliers_window)
        suppliers_frame.config(background='grey')
        supplier_name_entry = self.create_label_with_entry_field(suppliers_frame, 'НАЗВАНИЕ ПОСТАВЩИКА: ')
        supplier_country_combobox = self.create_label_with_combobox_selection(suppliers_frame, 'СТРАНА ПОСТАВКИ: ', self.countries)
        suppliers_data_wrapper = SuppliersDataWrapper(supplier_name_entry, supplier_country_combobox)
        self.create_insertion_button(suppliers_frame, SuppliersTableBehaviour, table, suppliers_data_wrapper)
        suppliers_frame.pack(anchor='s', padx=5, pady=5)

    def configure_employees_panel(self, table: Treeview) -> None:
        employees_frame = tk.Frame(self.insert_employees_window)
        employees_frame.config(background='grey')
        employee_name_entry = self.create_label_with_entry_field(employees_frame, 'ФИО СОТРУДНИКА: ')
        employee_post_selection = self.create_label_with_combobox_selection(employees_frame, 'ДОЛЖНОСТЬ СОТРУДНИКА: ', self.current_employee_posts)
        employees_data_wrapper = EmployeesDataWrapper(employee_name_entry, employee_post_selection)
        self.create_insertion_button(employees_frame, EmployeesTableBehaviour, table, employees_data_wrapper)
        employees_frame.pack(anchor='s', padx=5, pady=5)

    def configure_customers_panel(self, table: Treeview) -> None:
        customers_frame = tk.Frame(self.insert_customers_window)
        customers_frame.config(background='grey')
        customer_name_entry = self.create_label_with_entry_field(customers_frame, 'ФИО ЗАКАЗЧИКА: ')
        customer_phone_entry = self.create_label_with_entry_field(customers_frame, 'ТЕЛ. НОМЕР ЗАКАЗЧИКА: ')
        customers_data_wrapper = CustomersDataWrapper(customer_name_entry, customer_phone_entry)
        self.create_insertion_button(customers_frame, CustomersTableBehaviour, table, customers_data_wrapper)
        customers_frame.pack(anchor='s', padx=5, pady=5)

    def configure_detail_types_panel(self, table: Treeview) -> None:
        detail_types_frame = tk.Frame(self.insert_detail_types_window)
        detail_types_frame.config(background='grey')
        detail_type_name_entry = self.create_label_with_entry_field(detail_types_frame, 'ТИП ДЕТАЛИ: ')
        detail_type_description_entry = self.create_label_with_entry_field(detail_types_frame, 'ОПИСАНИЕ ДЕТАЛИ: ')
        detail_types_data_wrapper = DetailTypesDataWrapper(detail_type_name_entry, detail_type_description_entry)
        self.create_insertion_button(detail_types_frame, DetailTypesTableBehaviour, table, detail_types_data_wrapper)
        detail_types_frame.pack(anchor='s', padx=5, pady=5)

    def configure_details_panel(self, table: Treeview) -> None:
        details_frame = tk.Frame(self.insert_details_window)
        details_frame.config(background='grey')
        detail_name_entry = self.create_label_with_entry_field(details_frame, 'НАЗВАНИЕ ДЕТАЛИ: ')
        detail_type_selection = self.create_label_with_combobox_selection(details_frame, 'ТИП ДЕТАЛИ: ', self.current_detail_type_names)
        detail_car_model_selection = self.create_label_with_combobox_selection(details_frame, 'МОДЕЛЬ АВТО: ', self.current_car_model_names)
        detail_supplier_name_selection = self.create_label_with_combobox_selection(details_frame, 'ПОСТАВЩИК: ', self.current_supplier_names)
        detail_warranty_entry = self.create_label_with_entry_field(details_frame, 'ГАРАНТИЯ (ЛЕТ): ')
        detail_price_entry = self.create_label_with_entry_field(details_frame, 'ЦЕНА (В РУБ.)')
        details_data_wrapper = DetailsDataWrapper(detail_name_entry, detail_type_selection, detail_car_model_selection, detail_supplier_name_selection, detail_warranty_entry, detail_price_entry)
        self.create_insertion_button(details_frame, DetailsTableBehaviour, table, details_data_wrapper)
        details_frame.pack(anchor='s', padx=5, pady=5)

    def configure_customs_panel(self, table: Treeview) -> None:
        customs_frame = tk.Frame(self.insert_customs_window)
        customs_frame.config(background='grey')
        custom_delivery_date_entry = self.create_label_with_entry_field(customs_frame, 'ДАТА ОФОРМЛЕНИЯ (ГГГГ-ММ-ДД): ')
        custom_description_entry = self.create_label_with_entry_field(customs_frame, 'ОПИСАНИЕ ЗАКАЗА: ')
        custom_employee_selection = self.create_label_with_combobox_selection(customs_frame, 'КТО ВЫПОЛНЯЕТ: ', self.current_employee_names)
        custom_customer_selection = self.create_label_with_combobox_selection(customs_frame, 'ЗАКАЗЧИК: ', self.current_customer_names)
        customs_data_wrapper = CustomsDataWrapper(custom_delivery_date_entry, custom_description_entry, custom_employee_selection, custom_customer_selection)
        self.create_insertion_button(customs_frame, CustomsTableBehaviour, table, customs_data_wrapper)
        customs_frame.pack(anchor='s', padx=5, pady=5)

    def configure_sales_panel(self, table: Treeview) -> None:
        sales_frame = tk.Frame(self.insert_sales_window)
        sales_frame.config(background='grey')
        sales_custom_description_selection = self.create_label_with_combobox_selection(sales_frame, 'ОПИСАНИЕ ЗАКАЗА: ', self.current_custom_descriptions)
        sales_custom_detail_name = self.create_label_with_combobox_selection(sales_frame, 'НАЗВАНИЕ ДЕТАЛИ: ', self.current_detail_names)
        sales_quantity_entry = self.create_label_with_entry_field(sales_frame, 'КОЛИЧЕСТВО: ')
        sales_data_wrapper = SalesDataWrapper(sales_custom_description_selection, sales_custom_detail_name, sales_quantity_entry)
        self.create_insertion_button(sales_frame, SalesTableBehaviour, table, sales_data_wrapper)
        sales_frame.pack(anchor='s', padx=5, pady=5)


if __name__ == '__main__':
    application: MainApplication = MainApplication("Магазин автозапчастей / РГЗ УД")
    application.create_main_window()
