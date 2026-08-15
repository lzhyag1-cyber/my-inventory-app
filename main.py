# -*- coding: utf-8 -*-
"""
初夏库存管理 - Kivy 跨平台版
"""

import os
import sqlite3
from datetime import datetime
from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.label import Label
from kivy.uix.textinput import TextInput
from kivy.uix.recycleview import RecycleView
from kivy.uix.recycleview.views import RecycleDataViewBehavior
from kivy.uix.recycleboxlayout import RecycleBoxLayout
from kivy.uix.popup import Popup
from kivy.uix.gridlayout import GridLayout
from kivy.properties import BooleanProperty, ListProperty, StringProperty, ObjectProperty
from kivy.clock import Clock
from kivy.core.window import Window
from kivy.uix.scrollview import ScrollView

# 导出 Excel
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# 获取应用数据目录（iOS/Android 下可写）
from kivy.utils import platform
if platform == 'ios':
    from pyobjus import autoclass
    from pyobjus.dylib_manager import load_framework
    load_framework('/System/Library/Frameworks/UIKit.framework')
    UIDevice = autoclass('UIDevice')
    DOC_DIR = os.path.join(os.environ['HOME'], 'Documents')
elif platform == 'android':
    from android.storage import app_storage_path
    DOC_DIR = app_storage_path()
else:
    DOC_DIR = os.path.dirname(os.path.abspath(__file__))

DB_PATH = os.path.join(DOC_DIR, 'inventory.db')


# ==================== 数据库操作 ====================
class Database:
    def __init__(self):
        self.init_db()

    def init_db(self):
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('''
            CREATE TABLE IF NOT EXISTS inventory (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                date TEXT NOT NULL,
                product_name TEXT NOT NULL,
                quantity REAL NOT NULL,
                box_spec REAL NOT NULL,
                backup_weight REAL DEFAULT 0,
                price REAL NOT NULL
            )
        ''')
        conn.commit()
        conn.close()

    def get_all(self):
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('SELECT id, date, product_name, quantity, box_spec, backup_weight, price '
                  'FROM inventory ORDER BY date, id')
        rows = c.fetchall()
        conn.close()
        return rows

    def add(self, date, product, qty, box_spec, backup, price):
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('INSERT INTO inventory (date, product_name, quantity, box_spec, backup_weight, price) '
                  'VALUES (?,?,?,?,?,?)', (date, product, qty, box_spec, backup, price))
        conn.commit()
        conn.close()

    def update(self, id, date, product, qty, box_spec, backup, price):
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('UPDATE inventory SET date=?, product_name=?, quantity=?, box_spec=?, '
                  'backup_weight=?, price=? WHERE id=?',
                  (date, product, qty, box_spec, backup, price, id))
        conn.commit()
        conn.close()

    def delete(self, id):
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('DELETE FROM inventory WHERE id=?', (id,))
        conn.commit()
        conn.close()

    def delete_all(self):
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute('DELETE FROM inventory')
        conn.commit()
        conn.close()


# ==================== 列表项（用于 RecycleView） ====================
class InventoryItem(RecycleDataViewBehavior, BoxLayout):
    """单行数据显示"""
    index = None
    selected = BooleanProperty(False)
    selectable = BooleanProperty(True)

    def refresh_view_attrs(self, rv, index, data):
        self.index = index
        self.ids['lbl_id'].text = str(data['id'])
        self.ids['lbl_date'].text = data['date']
        self.ids['lbl_product'].text = data['product']
        self.ids['lbl_qty'].text = str(data['qty'])
        self.ids['lbl_box'].text = str(data['box'])
        self.ids['lbl_items'].text = f"{data['items']:.2f}"
        self.ids['lbl_backup'].text = f"{data['backup']:.2f}"
        self.ids['lbl_total'].text = f"{data['total']:.2f}"
        self.ids['lbl_value'].text = f"{data['value']:.2f}"
        return super().refresh_view_attrs(rv, index, data)

    def on_touch_down(self, touch):
        if super().on_touch_down(touch):
            return True
        if self.collide_point(*touch.pos) and self.selectable:
            self.parent.select_with_touch(self.index, touch)
        return False


# ==================== 主界面 ====================
class MainScreen(BoxLayout):
    rv = ObjectProperty(None)
    db = Database()
    filter_date = StringProperty('全部')

    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.load_data()

    def load_data(self):
        rows = self.db.get_all()
        filter_text = self.filter_date
        if filter_text != '全部':
            rows = [r for r in rows if r[1] == filter_text]

        data_list = []
        for row in rows:
            id_, date, product, qty, box_spec, backup, price = row
            items = qty * box_spec
            total = items + backup
            value = items * price
            data_list.append({
                'id': id_,
                'date': date,
                'product': product,
                'qty': qty,
                'box': box_spec,
                'items': items,
                'backup': backup,
                'total': total,
                'value': value,
            })
        self.rv.data = data_list
        total_value = sum(item['value'] for item in data_list)
        self.ids['status_label'].text = f"共 {len(data_list)} 条记录  总货值: ¥{total_value:,.2f}"

        # 更新筛选下拉按钮
        dates = sorted(set(r[1] for r in self.db.get_all()))
        spinner = self.ids.get('filter_spinner')
        if spinner:
            spinner.values = ['全部'] + dates
            if self.filter_date not in spinner.values:
                spinner.text = '全部'

    def add_record(self):
        show_edit_popup(self, None, self.db, self.load_data)

    def edit_record(self):
        if self.rv.selected_index is None:
            popup = Popup(title='提示', content=Label(text='请先选择一条记录'),
                          size_hint=(0.5, 0.3))
            popup.open()
            return
        idx = self.rv.selected_index
        data = self.rv.data[idx]
        record = (data['id'], data['date'], data['product'], data['qty'],
                  data['box'], data['backup'], data['value']/data['qty'] if data['qty']>0 else 0)
        show_edit_popup(self, record, self.db, self.load_data)

    def delete_record(self):
        if self.rv.selected_index is None:
            popup = Popup(title='提示', content=Label(text='请先选择一条记录'),
                          size_hint=(0.5, 0.3))
            popup.open()
            return
        idx = self.rv.selected_index
        record_id = self.rv.data[idx]['id']
        content = BoxLayout(orientation='vertical', padding=10, spacing=10)
        content.add_widget(Label(text=f'确定删除 ID={record_id} 的记录吗？'))
        btn_box = BoxLayout(size_hint_y=None, height=50, spacing=10)
        confirm = Button(text='确定')
        cancel = Button(text='取消')
        btn_box.add_widget(confirm)
        btn_box.add_widget(cancel)
        content.add_widget(btn_box)
        popup = Popup(title='确认删除', content=content, size_hint=(0.6, 0.4))
        def do_delete(instance):
            self.db.delete(record_id)
            popup.dismiss()
            self.load_data()
        confirm.bind(on_press=do_delete)
        cancel.bind(on_press=popup.dismiss)
        popup.open()

    def clear_all(self):
        if not self.rv.data:
            popup = Popup(title='提示', content=Label(text='没有数据可清空'),
                          size_hint=(0.5, 0.3))
            popup.open()
            return
        content = BoxLayout(orientation='vertical', padding=10, spacing=10)
        content.add_widget(Label(text='确定清空所有数据吗？不可恢复！'))
        btn_box = BoxLayout(size_hint_y=None, height=50, spacing=10)
        confirm = Button(text='确定')
        cancel = Button(text='取消')
        btn_box.add_widget(confirm)
        btn_box.add_widget(cancel)
        content.add_widget(btn_box)
        popup = Popup(title='确认清空', content=content, size_hint=(0.6, 0.4))
        def do_clear(instance):
            self.db.delete_all()
            popup.dismiss()
            self.load_data()
        confirm.bind(on_press=do_clear)
        cancel.bind(on_press=popup.dismiss)
        popup.open()

    def export_excel(self):
        rows = self.db.get_all()
        if not rows:
            popup = Popup(title='提示', content=Label(text='没有数据可导出'),
                          size_hint=(0.5, 0.3))
            popup.open()
            return

        filename = f"初夏库存_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        filepath = os.path.join(DOC_DIR, filename)

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Sheet1"

            headers = ['日期', '商品名', '件数', '箱规', '个数/斤', '备份斤数', '总斤数', '到仓价', '原料总货值']
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True, size=11, color="000000")
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

            for row_idx, record in enumerate(rows, start=2):
                id_, date, product, qty, box_spec, backup, price = record
                ws.cell(row=row_idx, column=1, value=date)
                ws.cell(row=row_idx, column=2, value=product)
                ws.cell(row=row_idx, column=3, value=qty)
                ws.cell(row=row_idx, column=4, value=box_spec)
                ws.cell(row=row_idx, column=5, value=f'=C{row_idx}*D{row_idx}')
                ws.cell(row=row_idx, column=6, value=backup)
                ws.cell(row=row_idx, column=7, value=f'=E{row_idx}+F{row_idx}')
                ws.cell(row=row_idx, column=8, value=price)
                ws.cell(row=row_idx, column=9, value=f'=E{row_idx}*H{row_idx}')

                for col in range(1, 10):
                    cell = ws.cell(row=row_idx, column=col)
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    if col in (3, 4, 5, 6, 7, 8, 9):
                        cell.number_format = '0.00'

            col_widths = {'A':10, 'B':14, 'C':10, 'D':10, 'E':12, 'F':12, 'G':12, 'H':10, 'I':14}
            for col, width in col_widths.items():
                ws.column_dimensions[col].width = width

            ws.row_dimensions[1].height = 25
            for row_idx in range(2, len(rows)+2):
                ws.row_dimensions[row_idx].height = 20

            thin_border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='thin')
            )
            for row in ws.iter_rows(min_row=1, max_row=len(rows)+1, min_col=1, max_col=9):
                for cell in row:
                    cell.border = thin_border

            if len(rows) > 1:
                date_groups = {}
                for idx, record in enumerate(rows, start=2):
                    date_val = record[1]
                    if date_val not in date_groups:
                        date_groups[date_val] = []
                    date_groups[date_val].append(idx)
                for date_val, rows_list in date_groups.items():
                    if len(rows_list) > 1:
                        start_row = rows_list[0]
                        end_row = rows_list[-1]
                        ws.merge_cells(start_row=start_row, start_column=1,
                                       end_row=end_row, end_column=1)
                        merged_cell = ws.cell(row=start_row, column=1)
                        merged_cell.alignment = Alignment(horizontal='center', vertical='center')

            wb.save(filepath)

            popup = Popup(title='导出成功', content=Label(text=f'文件已保存到:\n{filepath}'),
                          size_hint=(0.7, 0.4))
            popup.open()
        except Exception as e:
            popup = Popup(title='导出失败', content=Label(text=str(e)),
                          size_hint=(0.7, 0.4))
            popup.open()


# ==================== 添加/编辑弹窗 ====================
class EditPopup(Popup):
    def __init__(self, record_data, db, callback, **kwargs):
        super().__init__(**kwargs)
        self.record_data = record_data
        self.db = db
        self.callback = callback
        self.title = '编辑记录' if record_data else '添加记录'
        self.size_hint = (0.85, 0.75)
        self.auto_dismiss = False

        content = BoxLayout(orientation='vertical', spacing=10, padding=10)
        form = GridLayout(cols=2, spacing=10, size_hint_y=None, height=250)
        form.add_widget(Label(text='日期:'))
        self.date_input = TextInput(text='', hint_text='如 8.06', multiline=False)
        form.add_widget(self.date_input)

        form.add_widget(Label(text='商品名:'))
        self.product_input = TextInput(text='', hint_text='输入名称', multiline=False)
        form.add_widget(self.product_input)

        form.add_widget(Label(text='件数:'))
        self.qty_input = TextInput(text='', hint_text='数值', multiline=False, input_filter='float')
        form.add_widget(self.qty_input)

        form.add_widget(Label(text='箱规 (斤/件):'))
        self.box_input = TextInput(text='', hint_text='数值', multiline=False, input_filter='float')
        form.add_widget(self.box_input)

        form.add_widget(Label(text='备份斤数:'))
        self.backup_input = TextInput(text='', hint_text='数值，默认0', multiline=False, input_filter='float')
        form.add_widget(self.backup_input)

        form.add_widget(Label(text='到仓价 (元/斤):'))
        self.price_input = TextInput(text='', hint_text='数值', multiline=False, input_filter='float')
        form.add_widget(self.price_input)

        content.add_widget(form)

        btn_box = BoxLayout(size_hint_y=None, height=50, spacing=10)
        save_btn = Button(text='保存')
        cancel_btn = Button(text='取消')
        btn_box.add_widget(save_btn)
        btn_box.add_widget(cancel_btn)
        content.add_widget(btn_box)

        self.content = content

        if record_data:
            self.date_input.text = str(record_data[1])
            self.product_input.text = record_data[2]
            self.qty_input.text = str(record_data[3])
            self.box_input.text = str(record_data[4])
            self.backup_input.text = str(record_data[5] if record_data[5] else '0')
            self.price_input.text = str(record_data[6])

        save_btn.bind(on_press=self.save)
        cancel_btn.bind(on_press=self.dismiss)

    def save(self, instance):
        date = self.date_input.text.strip()
        product = self.product_input.text.strip()
        try:
            qty = float(self.qty_input.text) if self.qty_input.text else 0
            box = float(self.box_input.text) if self.box_input.text else 0
            backup = float(self.backup_input.text) if self.backup_input.text else 0
            price = float(self.price_input.text) if self.price_input.text else 0
        except ValueError:
            popup = Popup(title='输入错误', content=Label(text='请输入有效数字'),
                          size_hint=(0.5, 0.3))
            popup.open()
            return

        if not date or not product:
            popup = Popup(title='提示', content=Label(text='日期和商品名不能为空'),
                          size_hint=(0.5, 0.3))
            popup.open()
            return
        if qty <= 0 or box <= 0 or price <= 0:
            popup = Popup(title='提示', content=Label(text='件数、箱规、到仓价必须大于0'),
                          size_hint=(0.5, 0.3))
            popup.open()
            return

        if self.record_data is None:
            self.db.add(date, product, qty, box, backup, price)
        else:
            record_id = self.record_data[0]
            self.db.update(record_id, date, product, qty, box, backup, price)

        self.dismiss()
        if self.callback:
            self.callback()


def show_edit_popup(parent, record_data, db, callback):
    popup = EditPopup(record_data, db, callback)
    popup.open()


# ==================== Kivy App ====================
class InventoryApp(App):
    def build(self):
        if platform in ('win', 'linux', 'macosx'):
            Window.size = (1100, 650)
        main = MainScreen()
        return main


if __name__ == '__main__':
    InventoryApp().run()