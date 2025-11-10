
from kivy.config import Config
Config.set('graphics', 'width', '360')
Config.set('graphics', 'height', '640')
Config.set('graphics', 'resizable', False)

from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.textinput import TextInput
from kivy.uix.scrollview import ScrollView
from kivy.uix.gridlayout import GridLayout
from kivy.uix.togglebutton import ToggleButton
from kivy.core.window import Window
from kivy.graphics import Color, RoundedRectangle
from kivy.uix.widget import Widget
from kivy.uix.anchorlayout import AnchorLayout
from kivy.uix.screenmanager import ScreenManager, Screen, FadeTransition
from openpyxl.utils import get_column_letter
from kivy.uix.popup import Popup
from kivy.uix.label import Label
from kivy.clock import Clock
from kivy.utils import platform
import openpyxl
import shutil
from datetime import datetime
import sys, os


# --- لیست بخش‌ها برای هر دستگاه ---
device_sections_map = {
    'ES & SCADA': {
        'RECTIFIRE': {
            'numeric_fields': {
                'LOAD VOLT': {'unit': 'V', 'range': (200, 250)},
                'INPUT VOLT': {'unit': 'V', 'range': (180, 240)}
            },
            'option_fields': {
                'CHARGER STATUS': {
                    'options': ['A/I', 'A/B', 'A/C'],
                    'normal': 'A/I'
                },
                'FAULT&ALARM': {
                    'options': ['OK', 'NOK'],
                    'normal': 'OK'
                }
            }
        },
        'BUA01': {
            'numeric_fields': {
                'INC. 1 VOLT': {'unit': 'V', 'range': (210, 230)},
                'BUS-BAR 1 VOLT': {'unit': 'V', 'range': (210, 230)},
                'BUS-BAR 1 CURR': {'unit': 'A', 'range': (0, 100)},
                'INC. 2 CURR': {'unit': 'A', 'range': (0, 100)},
                'SELECTOR PANEL': {'unit': '', 'range': None}
            },
            'option_fields': {
                'POWER SUPPLY': {
                    'options': ['l', 'j', 'k'],
                    'normal': 'l'
                } 
            }
        }
    },
    'DG': {
        'DG1': {
            'numeric_fields': {
                'Battery voltage': {'unit': 'V', 'range': (26, 28)},
                'coolant temp': {'unit': '°C', 'range': (34, 100)}
            }, 
            'option_fields': {
                'level of fuel': {
                    'options': ['ok', 'Not ok'], 
                    'normal': 'ok'
                },
                'Leakage': {
                    'options': ['ok', 'Not ok'], 
                    'normal': 'ok'
                },
                'DG mode(Local panel)': {
                    'options': ['Auto', 'Manual'], 
                    'normal': 'Auto'
                },
                'DG mode(8610)': {
                    'options': ['Auto', 'Manual'], 
                    'normal': 'Auto'
                }

            }
        },
        'DG2': {
            'numeric_fields': {
                'Battery voltage': {'unit': 'V', 'range': (26, 28)},
                'coolant temp': {'unit': '°C', 'range': (34, 100)}
            }, 
            'option_fields': {
                'level of fuel': {
                    'options': ['ok', 'Not ok'], 
                    'normal': 'ok'
                },
                'Leakage': {
                    'options': ['ok', 'Not ok'], 
                    'normal': 'ok'
                },
                'DG mode(Local panel)': {
                    'options': ['Auto', 'Manual'], 
                    'normal': 'Auto'
                },
                'DG mode(8610)': {
                    'options': ['Auto', 'Manual'], 
                    'normal': 'Auto'
                }
            }
        }
    },
    'Battery ':{
        'Set1':{
            'numeric_fields': {
                'Battery voltage -set1': {'unit': 'V', 'range': ()},
                'Battery current-set1': {'unit': 'A', 'range': ()}
            }

        },
        'Set2':{
            'numeric_fields': {
                'Battery voltage -set2': {'unit': 'V', 'range': ()},
                'Battery current-set2': {'unit': 'A', 'range': ()}
            }

        },
        'Room':{
            'numeric_fields': {
                'Temp': {'unit': '°C', 'range': ()}
                
            },
            'option_fields': {
                'ventilaton fan is in service': {
                    'options': ['ok', 'Not ok'], 
                    'normal': 'ok'
                },
                'Battery sulphated': {
                    'options': ['ok', 'Not ok'], 
                    'normal': 'ok'
                },
                'Level of water': {
                    'options': ['ok', 'Not ok'], 
                    'normal': 'ok'
                }
            }

        }
    }
}

Window.clearcolor = (0.05, 0.12, 0.27, 1)
SKY_BLUE = (135 / 255, 206 / 255, 235 / 255, 1)
TEXT_COLOR = (1, 1, 1, 1)
GRAY = (0.7, 0.7, 0.7, 1)

def show_toast(message, duration=2):
    content = BoxLayout(orientation='vertical', padding=10)
    content.add_widget(Label(text=message, font_size=16))
    
    popup = Popup(title='',
                 content=content,
                 size_hint=(None, None),
                 size=(300, 150),
                 auto_dismiss=True,
                 background='atlas://data/images/defaulttheme/button_pressed')
    
    if duration > 0:
        Clock.schedule_once(popup.dismiss, duration)
    
    popup.open()

class ExcelHandler:
    def __init__(self, template_file='LOG SHEET 1.xlsx', save_dir='logs'):
        self.template_file = template_file
        self.save_dir = save_dir
        os.makedirs(self.save_dir, exist_ok=True)
        
    def save_form_data(self, form_data):
        """ذخیره داده‌های فرم در اکسل - اگر فایل امروز وجود دارد به آن اضافه کن"""
        try:
            print("🔄 شروع فرآیند ذخیره‌سازی...")
            print(f"📋 داده‌های دریافتی: {form_data}")
            
            # بررسی وجود فایل template
            if not os.path.exists(self.template_file):
                print(f"❌ فایل template یافت نشد: {self.template_file}")
                return False
            
            # ایجاد نام فایل خروجی با تاریخ امروز
            today = datetime.now().strftime("%Y-%m-%d")
            output_path = os.path.join(self.save_dir, f"GT_Log_{today}.xlsx")
            
            # بررسی اگر فایل امروز وجود دارد
            if os.path.exists(output_path):
                print(f"✅ فایل امروز موجود است: {output_path}")
                print("📖 استفاده از فایل موجود و اضافه کردن داده‌های جدید...")
                # از فایل موجود استفاده کن
                wb = openpyxl.load_workbook(output_path)
            else:
                print(f"📋 ایجاد فایل جدید برای امروز: {output_path}")
                # ایجاد فایل جدید از روی template
                shutil.copy2(self.template_file, output_path)
                wb = openpyxl.load_workbook(output_path)
            
            device_name = form_data.get('device', 'General')
            print(f"📊 دستگاه انتخاب شده: {device_name}")
            
            # انتخاب شیت مربوط به دستگاه
            if device_name in wb.sheetnames:
                ws = wb[device_name]
                print(f"✅ شیت {device_name} پیدا شد")
            else:
                print(f"⚠ شیت {device_name} یافت نشد، استفاده از اولین شیت")
                ws = wb[wb.sheetnames[0]]
            
            # پیدا کردن ستون زمان
            time_value = form_data.get('time', '0')
            print(f"⏰ زمان انتخاب شده: {time_value}")
            
            time_col = self._find_time_column(ws, time_value)
            if time_col is None:
                print("❌ ستون زمان یافت نشد")
                return False
            
            print(f"✅ ستون زمان: {time_col}")
            
            # بررسی اگر این سلول قبلاً پر شده است
            existing_value = None
            try:
                # اینجا باید یک سلول نمونه را چک کنیم تا ببینیم قبلاً پر شده یا نه
                # مثلاً اولین فیلد از اولین بخش را چک می‌کنیم
                sections_data = form_data.get('sections', {})
                if sections_data:
                    first_section = list(sections_data.keys())[0]
                    first_field = list(sections_data[first_section].keys())[0]
                    
                    # پیدا کردن موقعیت فیلد
                    section_position = self._find_exact_section_position(ws, first_section)
                    if section_position:
                        field_column = self._find_field_column_near_section(ws, section_position)
                        if field_column:
                            field_row = self._find_exact_field_row(ws, first_field, section_position, field_column)
                            if field_row:
                                existing_value = ws.cell(row=field_row, column=time_col).value
            except:
                pass
            
            if existing_value is not None:
                print(f"⚠ هشدار: سلول ({field_row}, {time_col}) قبلاً با مقدار '{existing_value}' پر شده است")
                print("📝 مقدار جدید جایگزین خواهد شد")
            
            # پردازش تمام بخش‌ها
            sections_data = form_data.get('sections', {})
            print(f"📝 بخش‌های برای پردازش: {list(sections_data.keys())}")
            
            for section_name, fields in sections_data.items():
                print(f"\n🎯 شروع پردازش بخش: {section_name}")
                print(f"📋 فیلدهای این بخش: {list(fields.keys())}")
                
                # پیدا کردن موقعیت دقیق این بخش در اکسل
                section_position = self._find_exact_section_position(ws, section_name)
                
                if not section_position:
                    print(f"⚠ بخش {section_name} در اکسل یافت نشد")
                    continue
                
                print(f"✅ بخش {section_name} در سطر {section_position['section_row']}, ستون {section_position['section_col']} پیدا شد")
                
                # پیدا کردن ستون فielدها برای این بخش
                field_column = self._find_field_column_near_section(ws, section_position)
                if not field_column:
                    print(f"⚠ ستون فیلدها برای بخش {section_name} یافت نشد")
                    continue
                
                print(f"✅ ستون فیلدها برای بخش {section_name}: {field_column}")
                
                # پردازش تمام فیلدهای این بخش
                for field_name, field_value in fields.items():
                    print(f"  📋 پردازش فیلد: {field_name} = {field_value}")
                    
                    # پیدا کردن سطر دقیق این فیلد در محدوده بخش
                    field_row = self._find_exact_field_row(ws, field_name, section_position, field_column)
                    
                    if field_row:
                        print(f"    ✅ سطر فیلد پیدا شد: {field_row}")
                        
                        # بررسی اگر سلول قبلاً پر شده
                        current_value = ws.cell(row=field_row, column=time_col).value
                        if current_value is not None:
                            print(f"    ⚠ سلول قبلاً با مقدار '{current_value}' پر شده بود")
                        
                        # ذخیره مقدار در سلول مناسب
                        ws.cell(row=field_row, column=time_col, value=field_value)
                        print(f"    ✅ مقدار {field_value} در سلول ({field_row}, {time_col}) ذخیره شد")
                    else:
                        print(f"    ❌ سطر برای فیلد {field_name} یافت نشد")
            
            print("💾 ذخیره فایل اکسل...")
            wb.save(output_path)
            print(f"✅ داده‌ها با موفقیت در {output_path} ذخیره شدند")
            
            # نمایش اطلاعات فایل
            file_size = os.path.getsize(output_path) / 1024  # به کیلوبایت
            print(f"📊 حجم فایل: {file_size:.2f} KB")
            print(f"🕒 زمان ذخیره‌سازی: {datetime.now().strftime('%H:%M:%S')}")
            
            return True
            
        except Exception as e:
            print(f"❌ خطا در ذخیره داده‌ها: {str(e)}")
            import traceback
            traceback.print_exc()
            return False
    

    def check_existing_file(self, date_str=None):
        """بررسی اگر فایل با تاریخ مشخص وجود دارد"""
        if date_str is None:
            date_str = datetime.now().strftime("%Y-%m-%d")
        
        output_path = os.path.join(self.save_dir, f"GT_Log_{date_str}.xlsx")
        
        if os.path.exists(output_path):
            # اطلاعات فایل موجود
            file_size = os.path.getsize(output_path) / 1024
            mod_time = datetime.fromtimestamp(os.path.getmtime(output_path))
            
            print(f"✅ فایل موجود: {output_path}")
            print(f"📊 حجم: {file_size:.2f} KB")
            print(f"🕒 آخرین تغییر: {mod_time.strftime('%Y-%m-%d %H:%M:%S')}")
            
            return output_path, True
        else:
            print(f"❌ فایل برای تاریخ {date_str} یافت نشد")
            return output_path, False
    def get_worksheet(self, wb, device_name):
        """پیدا کردن شیت با تطبیق انعطاف‌پذیر نام"""
        try:
            # اول نام دقیق رو چک کن
            if device_name in wb.sheetnames:
                return wb[device_name]
            
            # اگر دقیق پیدا نشد، به صورت case-insensitive جستجو کن
            device_lower = device_name.lower()
            for sheet_name in wb.sheetnames:
                if sheet_name.lower() == device_lower:
                    return wb[sheet_name]
            
            # اگر هنوز پیدا نشد، جستجوی partial انجام بده
            for sheet_name in wb.sheetnames:
                if device_lower in sheet_name.lower():
                    print(f"✅ شیت مشابه پیدا شد: '{sheet_name}' برای دستگاه '{device_name}'")
                    return wb[sheet_name]
            
            # همه شیت‌ها رو برای دیباگ نمایش بده
            print(f"📋 تمام شیت‌های موجود: {wb.sheetnames}")
            return wb[wb.sheetnames[0]]
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن شیت: {e}")
            return wb[wb.sheetnames[0]]


    def _get_merged_cell_value(self, worksheet, row, col):
            
        for mr in worksheet.merged_cells.ranges:
            if mr.min_row <= row <= mr.max_row and mr.min_col <= col <= mr.max_col:
                return worksheet.cell(row=mr.min_row, column=mr.min_col).value
        return worksheet.cell(row=row, column=col).value


    def _find_exact_field_row(self, worksheet, field_name, section_position, field_column):
        """
        جستجو برای نام فیلد در ستون field_column؛
        شروع از همان ردیف section_position['section_row'] (در صورت قرار گرفتن فیلد روی همان ردیف)
        و استفاده از _get_merged_cell_value برای خواندن صحیح مقادیر merge شده.
        """
        try:
            section_row = section_position['section_row']
            mapped_name = self.map_field_name(field_name)
            search_str = str(mapped_name).lower()

            print(f"🔍 پیدا کردن فیلد '{field_name}' near بخش در سطر {section_row}")

            # از خود سطر بخش شروع کن (نه سطر بعدی)
            start_row = section_row
            end_row = min(section_row + 20, worksheet.max_row)  # محدودهٔ جستجو تا ۲۰ سطر پایین‌تر

            for row in range(start_row, end_row + 1):
                cell_value = self._get_merged_cell_value(worksheet, row, field_column)

                if cell_value:
                    cell_str = str(cell_value).lower()
                    if search_str in cell_str:
                        print(f"✅ فیلد '{mapped_name}' در سطر {row} پیدا شد: '{cell_value}'")
                        return row

            print(f"❌ فیلد '{field_name}' در محدوده بخش یافت نشد")
            return None

        except Exception as e:
            print(f"❌ خطا در پیدا کردن فیلد: {e}")
            return None


    def _find_exact_section_position(self, worksheet, section_name):
        """پیدا کردن موقعیت دقیق یک بخش در اکسل"""
        try:
            print(f"🔍 پیدا کردن موقعیت دقیق بخش: {section_name}")
            
            # ابتدا به دنبال نام دقیق بخش بگرد
            for row in range(1, worksheet.max_row + 1):
                for col in range(1, worksheet.max_column + 1):
                    cell_value = worksheet.cell(row=row, column=col).value
                    
                    if cell_value and str(cell_value).strip().lower() == section_name.lower():
                        print(f"✅ بخش {section_name} در سطر {row}, ستون {col} پیدا شد")
                        return {'section_row': row, 'section_col': col}
            
            # اگر نام دقیق پیدا نشد، به دنبال بخشی بگرد که شامل این نام باشد
            for row in range(1, worksheet.max_row + 1):
                for col in range(1, worksheet.max_column + 1):
                    cell_value = worksheet.cell(row=row, column=col).value
                    
                    if cell_value and section_name.lower() in str(cell_value).lower():
                        print(f"✅ بخش مشابه {section_name} در سطر {row}, ستون {col} پیدا شد: '{cell_value}'")
                        return {'section_row': row, 'section_col': col}
            
            print(f"❌ بخش {section_name} یافت نشد")
            return None
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن موقعیت بخش: {e}")
            return None


    def _find_field_column_near_section(self, worksheet, section_position):
        """پیدا کردن ستون فیلدها در نزدیکی بخش"""
        try:
            section_row = section_position['section_row']
            section_col = section_position['section_col']
            
            print(f"🔍 پیدا کردن ستون فیلدها near بخش در سطر {section_row}")
            
            # معمولاً فیلدها در ستون‌های سمت راست بخش هستند
            # ابتدا ستون‌های مجاور را بررسی کن
            for col_offset in [1, 2, 3, -1, -2, -3]:  # راست و چپ را بررسی کن
                check_col = section_col + col_offset
                if 1 <= check_col <= worksheet.max_column:
                    cell_value = worksheet.cell(row=section_row, column=check_col).value
                    if cell_value and isinstance(cell_value, str) and len(cell_value.strip()) > 2:
                        print(f"✅ ستون فیلدها پیدا شد: {check_col} ('{cell_value}')")
                        return check_col
            
            # اگر در ردیف بخش پیدا نشد، در ردیف‌های پایین‌تر جستجو کن
            for row in range(section_row + 1, min(section_row + 10, worksheet.max_row + 1)):
                for col in range(1, min(10, worksheet.max_column + 1)):
                    cell_value = worksheet.cell(row=row, column=col).value
                    if cell_value and isinstance(cell_value, str) and len(cell_value.strip()) > 2:
                        # چک کن که این سلول مربوط به واحدها نباشد
                        unit_indicators = ['ºc', 'bar', 'v', 'a', 'kv', 'ka', 'mw', 'mbar', '%', 'ok/not ok', 'auto/manual']
                        if not any(indicator in str(cell_value).lower() for indicator in unit_indicators):
                            print(f"✅ ستون فیلدها پیدا شد: {col} در سطر {row} ('{cell_value}')")
                            return col
            
            print("❌ ستون فیلدها یافت نشد")
            return None
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن ستون فیلدها: {e}")
            return None    
    def debug_all_columns(self, worksheet, max_rows=20, max_cols=10):
        """دیباگ تمام ستون‌های مهم"""
        print("🔍 دیباگ تمام ستون‌های مهم:")
        
        for col in range(1, min(max_cols + 1, worksheet.max_column + 1)):
            print(f"\n📊 ستون {col}:")
            has_data = False
            
            for row in range(1, min(max_rows + 1, worksheet.max_row + 1)):
                cell_value = worksheet.cell(row=row, column=col).value
                if cell_value:
                    print(f"   سطر {row}: '{cell_value}'")
                    has_data = True
            
            if not has_data:
    
    
    
                print("   (بدون داده)")

    def map_field_name(self, field_name):
        """تطبیق نام فیلد با نام‌های موجود در اکسل"""
        field_mapping = {
            'battery voltage': 'Battery voltage',
            'coolant temp': 'coolant temp', 
            'level of fuel': 'Level of fuel',
            'leakage': 'Leakage',
            'dg model(local panel)': 'DG mode(Local panel)',
            'dg mode(local panel)': 'DG mode(Local panel)',
            'dg mode(8610)': 'DG mode(8610)',
            
            # برای سایر دستگاه‌ها
            'voltage': 'Voltage',
            'current': 'Current', 
            'temperature': 'Temperature',
            'pressure': 'Pressure',
            'level': 'Level',
            'status': 'Status'
        }
        
        lower_field = field_name.lower()
        return field_mapping.get(lower_field, field_name)  
    def _find_field_row(self, worksheet, field_name):
        """پیدا کردن سطر مربوط به یک فیلد خاص"""
        try:
            print(f"🔍 جستجوی فیلد: '{field_name}'")
            
            # جستجو در تمام سطرها و ستون‌ها
            for row in range(1, worksheet.max_row + 1):
                for col in range(1, worksheet.max_column + 1):
                    cell_value = worksheet.cell(row=row, column=col).value
                    
                    if cell_value and str(field_name).lower() in str(cell_value).lower():
                        print(f"✅ فیلد '{field_name}' در سطر {row}, ستون {col} پیدا شد: '{cell_value}'")
                        return row
            
            print(f"❌ فیلد '{field_name}' در هیچ‌یک از سلول‌ها یافت نشد")
            return None
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن سطر فیل드: {e}")
            return None
    def debug_time_row(self, worksheet):
        """برای دیباگ کردن سطر اول (زمان‌ها)"""
        print("🔍 دیباگ سطر اول (زمان‌ها):")
        
        time_row = 1
        row_data = []
        
        for col in range(1, worksheet.max_column + 1):
            cell_value = worksheet.cell(row=time_row, column=col).value
            if cell_value is not None:
                row_data.append(f"ستون {col}: '{cell_value}'")
        
        print(f"سطر 1: {', '.join(row_data)}")
        
        # نمایش کامل‌تر برای دیباگ
        print("\n📋 تمام سلول‌های سطر اول:")
        for col in range(1, worksheet.max_column + 1):
            cell_value = worksheet.cell(row=time_row, column=col).value
            print(f"ستون {col} ({get_column_letter(col)}): '{cell_value}'")
    
    def _find_time_column(self, worksheet, time_value):
        try:
            # تبدیل زمان به عدد (مثلاً "04:00" به 4)
            if ":" in str(time_value):
                time_num = int(time_value.split(":")[0])
            else:
                time_num = int(time_value)
            
            print(f"🔍 جستجوی زمان: {time_value} -> {time_num}")
            
            # زمان‌ها در سطر اول هستند (ردیف 1)
            time_row = 1
            
            # از ستون اول تا آخر جستجو کن
            for col in range(1, worksheet.max_column + 1):
                cell_value = worksheet.cell(row=time_row, column=col).value
                
                if cell_value is not None:
                    cell_str = str(cell_value)
                    print(f"   بررسی ستون {col}: '{cell_str}'")
                    
                    # چک کن اگر سلول حاوی عدد مورد نظر ما باشد
                    if str(time_num) in cell_str:
                        print(f"✅ ستون زمان پیدا شد: ستون {col} ('{cell_str}')")
                        return col
            
            print("❌ ستون زمان یافت نشد در سطر اول")
            return None
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن ستون زمان: {e}")
            return None


    def find_field_column(self, worksheet):
        """پیدا کردن ستونی که شامل فیلدها است"""
        try:
            print("🔍 در حال پیدا کردن ستون فیلدها...")
            
            # بررسی 20 سطر اول و 10 ستون اول
            for col in range(1, min(11, worksheet.max_column + 1)):
                field_count = 0
                print(f"📊 بررسی ستون {col}:")
                
                for row in range(1, min(21, worksheet.max_row + 1)):
                    cell_value = worksheet.cell(row=row, column=col).value
                    if cell_value and isinstance(cell_value, str) and len(cell_value.strip()) > 3:
                        print(f"   سطر {row}: '{cell_value}'")
                        field_count += 1
                
                # اگر در این ستون چندین فیلد پیدا شد، احتمالاً ستون فیلدها است
                if field_count >= 3:  # حداقل 3 فیلد پیدا شده
                    print(f"✅ ستون فیلدها پیدا شد: ستون {col}")
                    return col
            
            print("❌ ستون فیلدها یافت نشد")
            return None
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن ستون فیلدها: {e}")
    
            return None
    
            
    def _find_field_row(self, worksheet, field_name, field_column=None):
        """پیدا کردن سطر مربوط به یک فیلد خاص"""
        try:
            # اگر ستون فیلدها مشخص نیست، آن را پیدا کن
            if field_column is None:
                field_column = self.find_field_column(worksheet)
                if field_column is None:
                    print("❌ ستون فیلدها یافت نشد")
                    return None
            
            print(f"🔍 جستجوی فیلد: '{field_name}' در ستون {field_column}")
            
            # تطبیق نام فیلد
            mapped_name = self.map_field_name(field_name)
            search_str = str(mapped_name).lower()
            
            # در ستون فیلدها جستجو کن
            for row in range(1, worksheet.max_row + 1):
                cell_value = worksheet.cell(row=row, column=field_column).value
                
                if cell_value:
                    cell_str = str(cell_value).lower()
                    
                    if search_str in cell_str:
                        print(f"✅ فیلد '{mapped_name}' در سطر {row} پیدا شد: '{cell_value}'")
                        return row, field_column
            
            print(f"❌ فیلد '{mapped_name}' در ستون {field_column} یافت نشد")
            return None, field_column
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن سطر فیلد: {e}")
            return None, field_column
    



    def _find_sections_for_device(self, worksheet, device_row, device_col):
        """پیدا کردن تمام بخش‌های یک دستگاه"""
        try:
            print(f"🔍 پیدا کردن بخش‌های دستگاه در سطر {device_row}")
            
            sections = []
            current_section = None
            
            # از سطر دستگاه به بعد رو بررسی کن
            for row in range(device_row + 1, worksheet.max_row + 1):
                # سلول همستون با دستگاه رو بررسی کن (معمولاً بخش‌ها در همین ستون هستند)
                section_cell = worksheet.cell(row=row, column=device_col).value
                
                if section_cell and section_cell.strip():
                    # اگر سلول خالی نیست، ممکنه یک بخش جدید باشه
                    if not current_section or section_cell != current_section['name']:
                        current_section = {
                            'name': section_cell,
                            'start_row': row,
                            'end_row': None,
                            'field_column': None
                        }
                        sections.append(current_section)
                        print(f"✅ بخش جدید پیدا شد: {section_cell} در سطر {row}")
                
                # اگر بخش جاری داریم، ستون فیلدهای اون رو پیدا کن
                if current_section and current_section['field_column'] is None:
                    field_col = self._find_field_column_for_row(worksheet, row)
                    if field_col:
                        current_section['field_column'] = field_col
                        print(f"✅ ستون فیلدها برای بخش {current_section['name']}: {field_col}")
            
            return sections
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن بخش‌ها: {e}")
    
    
    
            return []
        
    def _find_device_position(self, worksheet, device_name):
        """پیدا کردن موقعیت دستگاه در شیت"""
        try:
            print(f"🔍 پیدا کردن موقعیت دستگاه: {device_name}")
            
            for row in range(1, worksheet.max_row + 1):
                for col in range(1, worksheet.max_column + 1):
                    cell_value = worksheet.cell(row=row, column=col).value
                    
                    if cell_value and device_name.lower() in str(cell_value).lower():
                        print(f"✅ دستگاه {device_name} در سطر {row}, ستون {col} پیدا شد: '{cell_value}'")
                        return row, col
            
            print(f"❌ دستگاه {device_name} یافت نشد")
            return None, None
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن دستگاه: {e}")
            return None, None

    def find_device_structure(self, worksheet, device_name):
        """پیدا کردن ساختار سلسله مراتبی دستگاه و بخش‌های آن"""
        try:
            print(f"🔍 پیدا کردن ساختار دستگاه: {device_name}")
            
            device_row, device_col = self._find_device_position(worksheet, device_name)
            if not device_row:
                print(f"❌ دستگاه {device_name} یافت نشد")
                return None
            
            print(f"✅ دستگاه {device_name} در سطر {device_row}, ستون {device_col} پیدا شد")
            
            # پیدا کردن تمام بخش‌های این دستگاه
            sections = self._find_sections_for_device(worksheet, device_row, device_col)
            
            return {
                'device_row': device_row,
                'device_col': device_col,
                'sections': sections
            }
            
        except Exception as e:
            print(f"❌ خطا در پیدا کردن ساختار دستگاه: {e}")
            return None
    def _save_operator_info(self, worksheet, form_data):
        """ذخیره اطلاعات اپراتورها در اکسل"""
        try:
            operator_info = {
                'shift': form_data.get('shift', ''),
                'shift_leader': form_data.get('shift_leader', ''),
                'shift_engineer': form_data.get('shift_engineer', ''),
                'date': form_data.get('date', '')
            }
            
            # اطلاعات معمولاً در سطرهای 1-5 قرار می‌گیرند
            for row in range(1, 6):
                cell_value = worksheet.cell(row=row, column=1).value
                
                if cell_value:
                    cell_str = str(cell_value).lower()
                    
                    if 'shift' in cell_str and 'engineer' not in cell_str:
                        worksheet.cell(row=row, column=2).value = operator_info['shift']
                    elif 'leader' in cell_str:
                        worksheet.cell(row=row, column=2).value = operator_info['shift_leader']
                    elif 'engineer' in cell_str:
                        worksheet.cell(row=row, column=2).value = operator_info['shift_engineer']
                    elif 'date' in cell_str:
                        worksheet.cell(row=row, column=2).value = operator_info['date']
                        
            print("✅ اطلاعات اپراتورها ذخیره شد")
                
        except Exception as e:
            print(f"⚠ خطا در ذخیره اطلاعات اپراتورها: {e}")
    
    def _check_field_status(self, device, section_name, field_name, field_value):
        """بررسی اینکه مقدار فیلد در محدوده مجاز است یا نه"""
        try:
            # این بخش باید با توجه به ساختار device_sections_map شما تنظیم شود
            # فعلاً یک نمونه ساده پیاده‌سازی می‌کنم
            
            # اگر مقدار خالی است، OK در نظر بگیر
            if field_value is None or field_value == "":
                return 'OK'
                
            # برای مقادیر عددی، بررسی محدوده
            try:
                numeric_value = float(field_value)
                # اینجا می‌توانید محدوده‌های خاص هر فیلد را بررسی کنید
                # به عنوان مثال ساده:
                if numeric_value < 0:
                    return 'ERROR'
            except ValueError:
                # اگر مقدار عددی نبود، OK در نظر بگیر
                pass
                
            return 'OK'
            
        except Exception as e:
            print(f"⚠ خطا در بررسی وضعیت فیلد: {e}")
            return 'OK'


class RoundedButton(Button):
    def __init__(self, bg_color=SKY_BLUE, text_color=(0, 0, 0, 1), **kwargs):
        super().__init__(**kwargs)
        self.background_normal = ''
        self.background_color = bg_color
        self.color = text_color
        self.radius = [15]
        with self.canvas.before:
            Color(*self.background_color)
            self.bg_rect = RoundedRectangle(size=self.size, pos=self.pos, radius=self.radius)
        self.bind(pos=self.update_graphics, size=self.update_graphics)

    def update_graphics(self, *args):
        self.bg_rect.pos = self.pos
        self.bg_rect.size = self.size

class SelectableButton(Button):
    def __init__(self, group_list, bg_color=SKY_BLUE, text_color=(0, 0, 0, 1), **kwargs):
        super().__init__(**kwargs)
        self.group_list = group_list
        self.default_color = bg_color
        self.default_text_color = text_color
        self.is_selected = False
        self.background_normal = ''
        self.background_color = bg_color
        self.color = text_color
        self.radius = [15]
        with self.canvas.before:
            Color(*self.background_color)
            self.bg_rect = RoundedRectangle(size=self.size, pos=self.pos, radius=self.radius)
        self.bind(pos=self.update_graphics, size=self.update_graphics)
        self.bind(on_press=self.on_select)

    def update_graphics(self, *args):
        self.bg_rect.pos = self.pos
        self.bg_rect.size = self.size

    def on_select(self, instance):
        for btn in self.group_list:
            btn.reset()
        self.background_color = GRAY
        self.color = (1, 1, 1, 1)
        self.is_selected = True
        self.update_canvas_color()

    def reset(self):
        self.background_color = self.default_color
        self.color = self.default_text_color
        self.is_selected = False
        self.update_canvas_color()

    def update_canvas_color(self):
        self.canvas.before.clear()
        with self.canvas.before:
            Color(*self.background_color)
            self.bg_rect = RoundedRectangle(size=self.size, pos=self.pos, radius=self.radius)

class FormScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.layout = BoxLayout(orientation='vertical', padding=20, spacing=10, size_hint_y=None)
        self.layout.bind(minimum_height=self.layout.setter('height'))

        self.shift_engineers_map = {
            'A': ['A. Engineer1', 'A. Engineer2', 'A. Engineer3', 'A. Engineer4'],
            'B': ['B. Engineer1', 'B. Engineer2', 'B. Engineer3', 'B. Engineer4'],
            'C': ['C. Engineer1', 'C. Engineer2', 'C. Engineer3', 'C. Engineer4'],
            'D': ['D. Engineer1', 'D. Engineer2', 'D. Engineer3', 'D. Engineer4']
        }

        self.layout.add_widget(Label(text='📋 GT11 ELEC Form', font_size=22,
                                     size_hint_y=None, height=50, color=TEXT_COLOR))

        date = str(datetime.now()).replace('-', '/')
        self.layout.add_widget(Label(text='DATE *', color=SKY_BLUE, size_hint_y=None, height=30))
        self.date_input = TextInput(text=date, size_hint_y=None, height=40, background_color=(1, 1, 1, 1),
                                    foreground_color=(0, 0, 0, 1))
        self.layout.add_widget(self.date_input)

        self.layout.add_widget(Label(text='TIME *', color=SKY_BLUE, size_hint_y=None, height=30))
        time_box = GridLayout(cols=3, spacing=5, size_hint_y=None, height=100)
        self.time_buttons = []
        for time in ['4:00', '8:00', '12:00', '16:00', '20:00', '0:00']:
            btn = SelectableButton(group_list=self.time_buttons, text=time, size_hint_y=None, height=40)
            self.time_buttons.append(btn)
            time_box.add_widget(btn)
        self.layout.add_widget(time_box)

        self.layout.add_widget(Label(text='ATTENDING SHIFT *', color=SKY_BLUE, size_hint_y=None, height=30))
        shift_box = GridLayout(cols=4, spacing=5, size_hint_y=None, height=50)
        self.shift_buttons = []
        for shift in ['A', 'B', 'C', 'D']:
            btn = SelectableButton(group_list=self.shift_buttons, text=shift, size_hint_y=None, height=40)
            btn.bind(on_press=self.on_shift_selected)
            self.shift_buttons.append(btn)
            shift_box.add_widget(btn)
        self.layout.add_widget(shift_box)

        self.layout.add_widget(Label(text='SHIFT LEADER *', color=SKY_BLUE, size_hint_y=None, height=30))
        leader_box = GridLayout(cols=1, spacing=5, size_hint_y=None)
        self.leader_buttons = []
        leaders = ['A. ERFANIAN', 'A. MAHDI-ZADE', 'J. YARI', 'M. AHMADI']
        leader_box.height = len(leaders) * 45
        for name in leaders:
            btn = SelectableButton(group_list=self.leader_buttons, text=name, size_hint_y=None, height=45)
            self.leader_buttons.append(btn)
            leader_box.add_widget(btn)
        self.layout.add_widget(leader_box)

        self.layout.add_widget(Label(text='SHIFT ENGINEER *', color=SKY_BLUE, size_hint_y=None, height=30))
        self.eng_box = GridLayout(cols=1, spacing=5, size_hint_y=None)
        self.eng_buttons = []
        self.eng_box.height = 0
        self.layout.add_widget(self.eng_box)

        btn_row = BoxLayout(orientation='horizontal', spacing=20, size_hint_y=None, height=40, padding=[10, 0])
        btn_cancel = RoundedButton(text='Cancel', size_hint=(None, None), size=(100, 35),
                                 bg_color=(1, 1, 1, 1), text_color=(0, 0, 0, 1))
        btn_cancel.bind(on_press=self.go_to_home)
        
        btn_next = RoundedButton(text='Next', size_hint=(None, None), size=(100, 35),
                               bg_color=(1, 1, 1, 1), text_color=(0, 0, 0, 1))
        btn_next.bind(on_press=self.go_to_next_page)
        
        btn_row.add_widget(btn_cancel)
        btn_row.add_widget(btn_next)
        self.layout.add_widget(btn_row)

        scroll = ScrollView(size_hint=(1, 1))
        scroll.add_widget(self.layout)
        self.add_widget(scroll)

    def on_shift_selected(self, instance):
        selected_shift = instance.text
        for btn in self.shift_buttons:
            btn.reset()
        instance.on_select(instance)
        self.eng_box.clear_widgets()
        self.eng_buttons = []
        engineers = self.shift_engineers_map.get(selected_shift, [])
        self.eng_box.height = len(engineers) * 45
        for name in engineers:
            btn = SelectableButton(group_list=self.eng_buttons, text=name, size_hint_y=None, height=45)
            self.eng_buttons.append(btn)
            self.eng_box.add_widget(btn)

    def go_to_home(self, instance):
        App.get_running_app().root.current = "form_screen"

    def go_to_next_page(self, instance):
        app = App.get_running_app()
        app.form_data = {}  # Reset form data
        
        # Validate required fields
        if not self.date_input.text:
            print("Error: Date is required")
            return
        
        # Get selected time (تبدیل به عدد)
        time_selected = False
        for btn in self.time_buttons:
            if btn.is_selected:
                # تبدیل "12:00" به "12"
                time_str = btn.text
                if ":" in time_str:
                    app.form_data['time'] = time_str.split(":")[0]
                else:
                    app.form_data['time'] = time_str
                time_selected = True
                break
                
        if not time_selected:
            print("Error: Time is required")
            return
            
        # Get selected shift
        shift_selected = False
        for btn in self.shift_buttons:
            if btn.is_selected:
                app.form_data['shift'] = btn.text
                shift_selected = True
                break
        if not shift_selected:
            print("Error: Shift is required")
            return
            
        # Get selected leader
        leader_selected = False
        for btn in self.leader_buttons:
            if btn.is_selected:
                app.form_data['shift_leader'] = btn.text
                leader_selected = True
                break
        if not leader_selected:
            print("Error: Shift leader is required")
            return
            
        # Get selected engineer
        engineer_selected = False
        for btn in self.eng_buttons:
            if btn.is_selected:
                app.form_data['shift_engineer'] = btn.text
                engineer_selected = True
                break
        if not engineer_selected:
            print("Error: Shift engineer is required")
            return
            
        app.form_data['date'] = self.date_input.text
        app.root.current = "device_screen"

class DeviceScreen(Screen):
    # لیست دستگاه ها
    DeviceList = [
        'ES & SCADA', 'ES & SCADA-TEMP', 'Battery-COM', 'MV-COM', 'BUB BUC-COM', 'Inverter-COM', 'LV-COM',
        'LV EMERGANCY-COM', 'BHT TRANS', 'DG', 'FIN FAN SKID', 'OUTDOOR&INDOOR GAS SKID', 'Turbocompressor',
        'HYDR.SKID', 'LUBE OIL SKID', 'Gen.coolers', 'SLIP RING', 'AIR INTAKE', 'Fuse box', 'BBE BUS BAR',
        'DC UPS', 'GATE WAY', 'CUN', 'BFE&BME', 'Battery ', 'Transformers', 'Electical Fire container',
        'Diesel Pump Container', 'CONTAINAR', 'source'
    ]

    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        layout = BoxLayout(orientation='vertical', padding=20, spacing=10)
        layout.add_widget(Label(text='Choose Device', font_size=22, size_hint_y=None, height=50, color=TEXT_COLOR))

        scroll = ScrollView(size_hint=(1, 1))
        self.device_box = GridLayout(cols=1, spacing=5, size_hint_y=None)
        self.device_box.bind(minimum_height=self.device_box.setter('height'))

        self.device_buttons = []
        for name in self.DeviceList:
            btn = SelectableButton(group_list=self.device_buttons, text=name, size_hint_y=None, height=40)
            btn.bind(on_press=self.select_device)
            self.device_buttons.append(btn)
            self.device_box.add_widget(btn)

        scroll.add_widget(self.device_box)
        layout.add_widget(scroll)

        btn_row = BoxLayout(orientation='horizontal', spacing=20, size_hint_y=None, height=40, padding=[10, 0])
        btn_prev = RoundedButton(text='Previous', size_hint=(None, None), size=(100, 35),
                               bg_color=(1, 1, 1, 1), text_color=(0, 0, 0, 1))
        btn_prev.bind(on_press=self.go_to_prev_page)
        btn_row.add_widget(btn_prev)
        layout.add_widget(btn_row)

        self.add_widget(layout)

    def go_to_prev_page(self, instance):
        App.get_running_app().root.current = "form_screen"

    def select_device(self, instance):
        app = App.get_running_app()
        for btn in self.device_buttons:
            btn.reset()
        instance.on_select(instance)
        app.form_data['device'] = instance.text
        app.root.current = "device_section_screen"

class DeviceSectionScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.layout = BoxLayout(orientation='vertical', padding=20, spacing=10)

        self.device_label = Label(text='', font_size=20, size_hint_y=None, height=40, color=TEXT_COLOR)
        self.layout.add_widget(self.device_label)

        self.scroll = ScrollView(size_hint=(1, 1))
        self.section_box = GridLayout(cols=1, spacing=10, size_hint_y=None, padding=[0, 0, 0, 10])
        self.section_box.bind(minimum_height=self.section_box.setter('height'))
        self.scroll.add_widget(self.section_box)
        self.layout.add_widget(self.scroll)

        btn_row = BoxLayout(orientation='horizontal', spacing=20, size_hint_y=None, height=40, padding=[10, 0])
        btn_prev = RoundedButton(text='Previous', size_hint=(None, None), size=(100, 35),
                               bg_color=(1, 1, 1, 1), text_color=(0, 0, 0, 1))
        btn_prev.bind(on_press=self.go_to_prev)

        btn_save = RoundedButton(text='Save All', size_hint=(None, None), size=(100, 35),
                               bg_color=(0.2, 0.6, 1, 1), text_color=(1, 1, 1, 1))
        btn_save.bind(on_press=self.save_all)

        btn_row.add_widget(btn_prev)
        btn_row.add_widget(btn_save)
        self.layout.add_widget(btn_row)

        self.add_widget(self.layout)

    def on_pre_enter(self):
        self.section_box.clear_widgets()
        app = App.get_running_app()
        device_name = app.form_data.get('device', 'Unknown')
        self.device_label.text = f"Device: {device_name}"

        sections_dict = device_sections_map.get(device_name, {})
        self.section_buttons = []
        for section_name in sections_dict.keys():
            btn = SelectableButton(group_list=self.section_buttons, text=section_name, size_hint_y=None, height=40)
            btn.bind(on_press=self.select_section)
            self.section_buttons.append(btn)
            self.section_box.add_widget(btn)

        self.section_box.add_widget(Widget(size_hint_y=None, height=15))

        self.comment_input = TextInput(
            hint_text='Enter comment...',
            size_hint_y=None,
            height=100,
            multiline=True
        )
        self.section_box.add_widget(self.comment_input)

    def select_section(self, instance):
        app = App.get_running_app()
        if 'sections' not in app.form_data:
            app.form_data['sections'] = {}

        section_name = instance.text
        app.form_data['selected_section'] = section_name  # ذخیره بخش انتخاب شده
        
        if section_name not in app.form_data['sections']:
            app.form_data['sections'][section_name] = {}
        
        print("Selected section:", section_name)
        print("Current form data:", app.form_data)
        app.root.current = 'device_detail_screen'

    def go_to_prev(self, instance):
        App.get_running_app().root.current = 'device_screen'

    def save_all(self, instance):
        app = App.get_running_app()
        app.form_data['comment'] = self.comment_input.text
        
        # مطمئن شویم زمان به درستی فرمت شده است
        if 'time' in app.form_data:
            time_str = app.form_data['time']
            if ":" in time_str:
                app.form_data['time'] = time_str.split(":")[0]
            print(f"🕒 زمان نهایی: {app.form_data['time']}")
        
        excel_handler = ExcelHandler()
        success = excel_handler.save_form_data(app.form_data)
        
        if success:
            show_toast('✅ داده‌ها با موفقیت ذخیره شدند')
            # بازگشت به صفحه اصلی
            app.root.current = 'form_screen'
        else:
            show_toast('❌ خطا در ذخیره داده‌ها')
        
        app.root.current = 'device_screen'




class DeviceDetailScreen(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.layout = BoxLayout(orientation='vertical', padding=[20, 40, 20, 20])
        self.sm = ScreenManager()
        self.layout.add_widget(self.sm)

        self.nav_bar = BoxLayout(size_hint_y=None, height=50, spacing=10, padding=[10, 0])
        
        self.btn_prev = RoundedButton(text='Previous', size_hint=(None, None), size=(100, 35),
                                    bg_color=(1, 1, 1, 1), text_color=(0, 0, 0, 1))
        self.btn_prev.bind(on_press=self.go_to_prev_field)
        
        self.btn_next_save = RoundedButton(text='Next >', 
                                         size_hint=(None, None), 
                                         size=(100, 35),
                                         bg_color=(1, 1, 1, 1),
                                         text_color=(0, 0, 0, 1))
        self.btn_next_save.bind(on_press=self.on_next_or_save)
        
        self.nav_bar.add_widget(self.btn_prev)
        self.nav_bar.add_widget(self.btn_next_save)
        self.layout.add_widget(self.nav_bar)

        self.add_widget(self.layout)

        self.current_field_index = 0
        self.field_screens = []

    def on_pre_enter(self):
        self.sm.clear_widgets()
        self.field_screens = []
        self.current_field_index = 0

        app = App.get_running_app()
        device = app.form_data.get('device', None)
        section = app.form_data.get('selected_section', None)  # ✅ سکشن انتخابی

        if device and section:
            fields_info = device_sections_map.get(device, {}).get(section, {})
            
            # Add numeric fields
            for field_name, field_data in fields_info.get('numeric_fields', {}).items():
                screen = FieldInputNumberScreen(
                    name=field_name,
                    field_name=field_name,
                    section=section,
                    unit=field_data.get('unit', ''),
                    value_range=field_data.get('range', None)
                )
                self.sm.add_widget(screen)
                self.field_screens.append(screen)
            
            # Add option fields
            for field_name, field_data in fields_info.get('option_fields', {}).items():
                screen = OptionSelectScreen(
                    name=field_name,
                    field_name=field_name,
                    device=device,
                    section=section,
                    options=field_data.get('options', []),
                    normal_option=field_data.get('normal', '')
                )
                self.sm.add_widget(screen)
                self.field_screens.append(screen)
            
            if self.field_screens:
                self.sm.current = self.field_screens[0].name
                self.update_button_states()


    def update_button_states(self):
        is_last = self.current_field_index == len(self.field_screens) - 1
        self.btn_next_save.text = 'Save' if is_last else 'Next >'
        self.btn_next_save.background_color = (0, 1, 0, 1) if is_last else (1, 1, 1, 1)

    def on_next_or_save(self, instance):
        app = App.get_running_app()
        if self.current_field_index < len(self.field_screens) - 1:
            self.current_field_index += 1
            self.sm.current = self.field_screens[self.current_field_index].name
        else:
            self._save_to_form_data(app)
            print(app.form_data)
        
        self.update_button_states()

    def go_to_prev_field(self, instance):
        if self.current_field_index == 0:
            App.get_running_app().root.current = 'device_section_screen'
        else:
            self.current_field_index -= 1
            self.sm.current = self.field_screens[self.current_field_index].name
            self.update_button_states()

    def save_all_data(self, instance):
        app = App.get_running_app()
        # app.form_data['comment'] = self.comment_input.text

        # داده‌های کلی
        device = app.form_data.get('device')
        date = datetime.now().strftime("%Y-%m-%d")
        time_value = '8:00'  # یا از فرم انتخاب ساعت بگیر

        excel_handler = ExcelHandler()

        try:
            # حلقه برای تمام بخش‌ها
            for section_name, fields in app.form_data.get('sections', {}).items():
                form_data = {
                    'device': device,
                    'date': date,
                    'time': time_value,
                    'section': section_name
                }
                form_data.update(fields)  # اضافه کردن تمام فیلدهای اون بخش

                excel_handler._save_data(form_data)

            show_toast("ok")
        except Exception as e:
            show_toast(f"⛔ error: {e}")

        app.root.current = 'device_screen'


    def _save_to_form_data(self, app):
        device = app.form_data.get('device')
        section = app.form_data.get('selected_section')  # ✅ سکشن انتخابی

        if not device or not section:
            return

        if 'sections' not in app.form_data:
            app.form_data['sections'] = {}
        
        section_data = {}
        for screen in self.field_screens:
            if hasattr(screen, 'text_input'):
                val = screen.text_input.text
            elif hasattr(screen, 'selected_option'):
                val = screen.selected_option
            else:
                val = None
            
            if val is not None:
                section_data[screen.field_name] = val

        app.form_data['sections'][section] = section_data
        app.root.current = 'device_section_screen'


# صفحه ی فیلد های عددی
class FieldInputNumberScreen(Screen):
    def __init__(self, field_name, section, unit='', value_range=None, **kwargs):
        super().__init__(**kwargs)
        self.field_name = field_name
        self.section = section
        self.unit = unit
        self.range = value_range

        main_layout = AnchorLayout(anchor_y='top', padding=[0, 40, 0, 0])

        layout = BoxLayout(
            orientation='vertical',
            padding=20,
            spacing=5,
            size_hint=(None, None),
            size=(400, 180)
        )
        label1 = Label(
            text=section,
            font_size=24,
            size_hint_y=None,
            height=50,
            color=SKY_BLUE
        )
        layout.add_widget(label1)

        label2 = Label(
            text=f"{field_name} ({self.unit})",
            font_size=24,
            size_hint_y=None,
            height=50,
            color=SKY_BLUE
        )
        layout.add_widget(label2)

        self.text_input = TextInput(
            multiline=False,
            font_size=28,
            size_hint_y=None,
            size_hint_x=None,
            width=130,
            input_filter='float',
            height=50,
            pos_hint={'right': 0.7, 'y': 0.5},
            background_color=(1, 1, 1, 1),
            foreground_color=(0, 0, 0, 1))
        self.text_input.bind(text=self.validate_input)
        layout.add_widget(self.text_input)

        self.error_label = Label(
            text='',
            font_size=20,
            size_hint_y=None,
            height=70,
            color=(1, 0, 0, 1)
        )
        layout.add_widget(self.error_label)

        main_layout.add_widget(layout)
        self.add_widget(main_layout)

    def validate_input(self, instance, value):
        if not value:
            self.error_label.text = ""
            return
            
        try:
            val = float(value)
            if self.range and (val < self.range[0] or val > self.range[1]):
                self.error_label.text = f"⚠ Value must be between {self.range[0]} and {self.range[1]}"
            else:
                self.error_label.text = ""
        except ValueError:
            self.error_label.text = "⚠ Please enter a valid number"

#  صفحه ی فیلد های گزینه ای
class OptionSelectScreen(Screen):
    def __init__(self, device, section, field_name, options, normal_option, **kwargs):
        super().__init__(**kwargs)
        self.device = device
        self.section = section
        self.field_name = field_name
        self.options = options
        self.normal_option = normal_option
        self.selected_option = None

        main_layout = AnchorLayout(anchor_y='top', padding=[0, 40, 0, 0])

        layout = BoxLayout(
            orientation='vertical',
            padding=20,
            spacing=10,
            size_hint=(None, None),
            size=(400, 400)
        )

        label1 = Label(
            text=section,
            font_size=24,
            size_hint_y=None,
            height=50,
            color=SKY_BLUE
        )
        layout.add_widget(label1)

        label2 = Label(
            text=field_name,
            font_size=24,
            size_hint_y=None,
            height=50,
            color=SKY_BLUE
        )
        layout.add_widget(label2)

        for opt in self.options:
            btn = ToggleButton(
                text=opt,
                group="options_group",
                background_normal='',
                background_color=(1, 1, 1, 1),
                color=(0, 0, 0, 1),
                size_hint_y=None,
                height=40
            )
            btn.bind(on_press=self.on_option_selected)
            layout.add_widget(btn)

        self.error_label = Label(
            text='',
            font_size=20,
            color=(1, 0, 0, 1),
            size_hint_y=None,
            height=30
        )
        layout.add_widget(self.error_label)

        main_layout.add_widget(layout)
        self.add_widget(main_layout)

    def on_option_selected(self, instance):
        self.selected_option = instance.text
        if self.selected_option != self.normal_option:
            self.error_label.text = f"Warning: Normal option is {self.normal_option}"
        else:
            self.error_label.text = ""

class FormApp(App):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.form_data = {}

    def build(self):
        sm = ScreenManager(transition=FadeTransition())
        sm.add_widget(FormScreen(name="form_screen"))
        sm.add_widget(DeviceScreen(name="device_screen"))
        sm.add_widget(DeviceSectionScreen(name="device_section_screen"))
        sm.add_widget(DeviceDetailScreen(name="device_detail_screen"))
        sm.current = "form_screen"
        print("lo")
        return sm

if __name__ == '__main__':
    FormApp().run()
