import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from reportlab.lib.pagesizes import A4, A5, A6
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Table, TableStyle
from bidi.algorithm import get_display
import arabic_reshaper
from PIL import Image, ImageTk
import os
import sys
import subprocess
from datetime import datetime

# Check and install packages
def install_packages():
    packages = ['reportlab', 'arabic-reshaper', 'python-bidi', 'openpyxl', 'python-docx', 'pillow']
    for pkg in packages:
        try:
            __import__(pkg.replace('-', '_').replace('python_', ''))
        except ImportError:
            subprocess.check_call([sys.executable, "-m", "pip", "install", pkg])

install_packages()

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

class SimpleInvoiceApp:
    def __init__(self, root):
        self.root = root
        self.root.title("صورت حساب فروشگاه")
        self.root.geometry("900x700")
        self.root.configure(bg='#f0f9ff')
        
        # Variables
        self.items = []
        self.logo_path = None
        
        # Colors - Blue & Green theme
        self.colors = {
            'bg': '#f0f9ff',
            'card': '#ffffff',
            'primary': '#0284c7',      # Ocean blue
            'secondary': '#0ea5e9',    # Sky blue  
            'accent': '#10b981',       # Emerald green
            'success': '#22c55e',      # Green
            'danger': '#ef4444',       # Red
            'text': '#0f172a',
            'text_light': '#64748b',
            'border': '#e2e8f0'
        }
        
        self.page_sizes = {'A4': A4, 'A5': A5, 'A6': A6}
        
        self.create_ui()
        
    def create_ui(self):
        # Main container with scrollbar
        container = tk.Frame(self.root, bg=self.colors['bg'])
        container.pack(fill='both', expand=True)
        
        # Create canvas and scrollbar
        self.canvas = tk.Canvas(container, bg=self.colors['bg'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=self.canvas.yview)
        
        # Create main frame inside canvas
        self.main_frame = tk.Frame(self.canvas, bg=self.colors['bg'])
        
        # Configure canvas
        self.canvas.configure(yscrollcommand=scrollbar.set)
        
        # Pack scrollbar and canvas
        scrollbar.pack(side='left', fill='y')
        self.canvas.pack(side='right', fill='both', expand=True)
        
        # Add main_frame to canvas
        self.canvas_window = self.canvas.create_window((0, 0), window=self.main_frame, anchor='nw')
        
        # Bind events
        self.main_frame.bind("<Configure>", self.on_frame_configure)
        self.canvas.bind("<Configure>", self.on_canvas_configure)
        self.canvas.bind_all("<MouseWheel>", self.on_mousewheel)
        
        # Content
        self.create_content()
        
    def on_frame_configure(self, event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        
    def on_canvas_configure(self, event):
        # Update canvas width to match frame
        canvas_width = event.width
        self.canvas.itemconfig(self.canvas_window, width=canvas_width)
        
    def on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        
    def create_content(self):
        # Header
        header = tk.Frame(self.main_frame, bg=self.colors['primary'], padx=20, pady=15)
        header.pack(fill='x', pady=(0, 20), padx=20)
        
        tk.Label(header, text="صورت حساب فروشگاه", 
                font=('B Nazanin', 22, 'bold'),
                bg=self.colors['primary'], fg='white').pack()
        
        # Content frame with padding
        content = tk.Frame(self.main_frame, bg=self.colors['bg'], padx=30, pady=10)
        content.pack(fill='both', expand=True)
        
        # === LOGO SECTION ===
        logo_frame = tk.LabelFrame(content, text=" لوگو فروشگاه ", 
                                  font=('B Nazanin', 12, 'bold'),
                                  bg=self.colors['card'], fg=self.colors['primary'],
                                  padx=15, pady=10)
        logo_frame.pack(fill='x', pady=10)
        
        btn_frame = tk.Frame(logo_frame, bg=self.colors['card'])
        btn_frame.pack(fill='x', pady=5)
        
        tk.Button(btn_frame, text="انتخاب لوگو", 
                 command=self.select_logo,
                 bg=self.colors['secondary'], fg='white',
                 font=('B Nazanin', 10), padx=15, pady=5).pack(side='right', padx=5)
        
        tk.Button(btn_frame, text="حذف لوگو", 
                 command=self.remove_logo,
                 bg=self.colors['text_light'], fg='white',
                 font=('B Nazanin', 10), padx=15, pady=5).pack(side='right', padx=5)
        
        self.logo_label = tk.Label(logo_frame, text="لوگویی انتخاب نشده",
                                  bg=self.colors['card'], fg=self.colors['text_light'],
                                  font=('B Nazanin', 10))
        self.logo_label.pack(anchor='e', pady=5)
        
        self.logo_preview = tk.Label(logo_frame, bg=self.colors['card'])
        self.logo_preview.pack(anchor='e')
        
        # === SHOP INFO ===
        shop_frame = tk.LabelFrame(content, text=" اطلاعات فروشگاه ", 
                                  font=('B Nazanin', 12, 'bold'),
                                  bg=self.colors['card'], fg=self.colors['primary'],
                                  padx=15, pady=10)
        shop_frame.pack(fill='x', pady=10)
        
        tk.Label(shop_frame, text="نام فروشگاه:", 
                font=('B Nazanin', 11), bg=self.colors['card']).pack(anchor='e', pady=(5, 2))
        self.shop_name = tk.Entry(shop_frame, font=('B Nazanin', 11), justify='right')
        self.shop_name.pack(fill='x', pady=2)
        self.shop_name.insert(0, "فروشگاه من")
        
        tk.Label(shop_frame, text="آدرس:", 
                font=('B Nazanin', 11), bg=self.colors['card']).pack(anchor='e', pady=(10, 2))
        self.shop_address = tk.Text(shop_frame, font=('B Nazanin', 11), 
                                   height=2, width=40)
        self.shop_address.pack(fill='x', pady=2)
        self.shop_address.insert('1.0', "تهران، خیابان اصلی")
        
        tk.Label(shop_frame, text="تلفن:", 
                font=('B Nazanin', 11), bg=self.colors['card']).pack(anchor='e', pady=(10, 2))
        self.shop_phone = tk.Entry(shop_frame, font=('B Nazanin', 11), justify='right')
        self.shop_phone.pack(fill='x', pady=2)
        self.shop_phone.insert(0, "۰۲۱-۱۲۳۴۵۶۷۸")
        
        # === CUSTOMER INFO ===
        cust_frame = tk.LabelFrame(content, text=" اطلاعات خریدار ", 
                                  font=('B Nazanin', 12, 'bold'),
                                  bg=self.colors['card'], fg=self.colors['primary'],
                                  padx=15, pady=10)
        cust_frame.pack(fill='x', pady=10)
        
        tk.Label(cust_frame, text="نام خریدار:", 
                font=('B Nazanin', 11), bg=self.colors['card']).pack(anchor='e', pady=(5, 2))
        self.customer_name = tk.Entry(cust_frame, font=('B Nazanin', 11), justify='right')
        self.customer_name.pack(fill='x', pady=2)
        
        tk.Label(cust_frame, text="شماره تماس:", 
                font=('B Nazanin', 11), bg=self.colors['card']).pack(anchor='e', pady=(10, 2))
        self.customer_phone = tk.Entry(cust_frame, font=('B Nazanin', 11), justify='right')
        self.customer_phone.pack(fill='x', pady=2)
        
        tk.Label(cust_frame, text="تاریخ:", 
                font=('B Nazanin', 11), bg=self.colors['card']).pack(anchor='e', pady=(10, 2))
        self.date = tk.Entry(cust_frame, font=('B Nazanin', 11), justify='right')
        self.date.pack(fill='x', pady=2)
        self.date.insert(0, datetime.now().strftime("%Y/%m/%d"))
        
        tk.Label(cust_frame, text="شماره فاکتور:", 
                font=('B Nazanin', 11), bg=self.colors['card']).pack(anchor='e', pady=(10, 2))
        self.invoice_num = tk.Entry(cust_frame, font=('B Nazanin', 11), justify='right')
        self.invoice_num.pack(fill='x', pady=2)
        self.invoice_num.insert(0, "۰۰۱")
        
        # === ITEMS SECTION ===
        items_frame = tk.LabelFrame(content, text=" لیست کالاها ", 
                                   font=('B Nazanin', 12, 'bold'),
                                   bg=self.colors['card'], fg=self.colors['primary'],
                                   padx=15, pady=10)
        items_frame.pack(fill='x', pady=10)
        
        # Headers
        headers = tk.Frame(items_frame, bg=self.colors['card'])
        headers.pack(fill='x', pady=5)
        
        tk.Label(headers, text="حذف", font=('B Nazanin', 10, 'bold'),
                bg=self.colors['card'], width=6).pack(side='right', padx=2)
        tk.Label(headers, text="جمع", font=('B Nazanin', 10, 'bold'),
                bg=self.colors['card'], width=10).pack(side='right', padx=2)
        tk.Label(headers, text="قیمت", font=('B Nazanin', 10, 'bold'),
                bg=self.colors['card'], width=12).pack(side='right', padx=2)
        tk.Label(headers, text="تعداد", font=('B Nazanin', 10, 'bold'),
                bg=self.colors['card'], width=8).pack(side='right', padx=2)
        tk.Label(headers, text="نام کالا", font=('B Nazanin', 10, 'bold'),
                bg=self.colors['card'], width=20).pack(side='right', padx=2)
        
        # Items container
        self.items_container = tk.Frame(items_frame, bg=self.colors['card'])
        self.items_container.pack(fill='x', pady=5)
        
        # Add first item
        self.add_item_row()
        
        # Add button
        tk.Button(items_frame, text="➕ افزودن کالا (Enter)", 
                 command=self.add_item_row,
                 bg=self.colors['accent'], fg='white',
                 font=('B Nazanin', 11, 'bold'), padx=20, pady=8).pack(pady=10)
        
        self.root.bind('<Return>', lambda e: self.add_item_row())
        
        # === TOTAL SECTION ===
        total_frame = tk.LabelFrame(content, text=" جمع کل ", 
                                   font=('B Nazanin', 12, 'bold'),
                                   bg=self.colors['card'], fg=self.colors['accent'],
                                   padx=15, pady=10)
        total_frame.pack(fill='x', pady=10)
        
        self.total_amount = tk.Label(total_frame, text="۰ تومان", 
                                    font=('B Nazanin', 18, 'bold'),
                                    bg=self.colors['card'], fg=self.colors['primary'])
        self.total_amount.pack(anchor='e', pady=5)
        
        self.total_words = tk.Label(total_frame, text="", 
                                   font=('B Nazanin', 11),
                                   bg=self.colors['card'], fg=self.colors['text'])
        self.total_words.pack(anchor='e', pady=5)
        
        # === SETTINGS ===
        settings_frame = tk.LabelFrame(content, text=" تنظیمات ", 
                                      font=('B Nazanin', 12, 'bold'),
                                      bg=self.colors['card'], fg=self.colors['primary'],
                                      padx=15, pady=10)
        settings_frame.pack(fill='x', pady=10)
        
        tk.Label(settings_frame, text="سایز کاغذ:", 
                font=('B Nazanin', 11), bg=self.colors['card']).pack(anchor='e', pady=5)
        
        self.page_size = ttk.Combobox(settings_frame, values=['A4', 'A5', 'A6'],
                                     state='readonly', font=('B Nazanin', 10))
        self.page_size.set('A4')
        self.page_size.pack(anchor='e', pady=5)
        
        # === BUTTONS ===
        btn_frame = tk.Frame(content, bg=self.colors['bg'], pady=20)
        btn_frame.pack(fill='x')
        
        tk.Button(btn_frame, text="🧮 محاسبه", 
                 command=self.calculate,
                 bg=self.colors['secondary'], fg='white',
                 font=('B Nazanin', 12, 'bold'), padx=20, pady=10).pack(side='right', padx=5)
        
        tk.Button(btn_frame, text="📄 PDF", 
                 command=lambda: self.export('pdf'),
                 bg=self.colors['primary'], fg='white',
                 font=('B Nazanin', 12, 'bold'), padx=20, pady=10).pack(side='right', padx=5)
        
        tk.Button(btn_frame, text="📊 Excel", 
                 command=lambda: self.export('excel'),
                 bg=self.colors['success'], fg='white',
                 font=('B Nazanin', 12, 'bold'), padx=20, pady=10).pack(side='right', padx=5)
        
        tk.Button(btn_frame, text="📝 Word", 
                 command=lambda: self.export('word'),
                 bg=self.colors['accent'], fg='white',
                 font=('B Nazanin', 12, 'bold'), padx=20, pady=10).pack(side='right', padx=5)
        
        tk.Button(btn_frame, text="🗑 پاک کردن", 
                 command=self.clear_all,
                 bg=self.colors['danger'], fg='white',
                 font=('B Nazanin', 11), padx=15, pady=8).pack(side='left', padx=5)
        
    def select_logo(self):
        path = filedialog.askopenfilename(filetypes=[("Images", "*.png *.jpg *.jpeg *.gif *.bmp")])
        if path:
            self.logo_path = path
            self.logo_label.config(text=os.path.basename(path), fg=self.colors['primary'])
            
            img = Image.open(path)
            img.thumbnail((80, 80))
            photo = ImageTk.PhotoImage(img)
            self.logo_preview.config(image=photo)
            self.logo_preview.image = photo
            
    def remove_logo(self):
        self.logo_path = None
        self.logo_label.config(text="لوگویی انتخاب نشده", fg=self.colors['text_light'])
        self.logo_preview.config(image='')
        
    def add_item_row(self):
        frame = tk.Frame(self.items_container, bg=self.colors['card'])
        frame.pack(fill='x', pady=2)
        
        # Delete button
        tk.Button(frame, text="❌", command=lambda f=frame: self.delete_row(f),
                 bg=self.colors['danger'], fg='white', font=('B Nazanin', 8), width=4).pack(side='right', padx=2)
        
        # Total
        total = tk.Entry(frame, font=('B Nazanin', 11), justify='right', 
                        width=10, state='readonly', readonlybackground='#f1f5f9')
        total.pack(side='right', padx=2)
        
        # Price
        price = tk.Entry(frame, font=('B Nazanin', 11), justify='right', width=12)
        price.pack(side='right', padx=2)
        
        # Quantity
        qty = tk.Entry(frame, font=('B Nazanin', 11), justify='center', width=8)
        qty.pack(side='right', padx=2)
        qty.insert(0, "1")
        
        # Name
        name = tk.Entry(frame, font=('B Nazanin', 11), justify='right', width=20)
        name.pack(side='right', padx=2)
        
        # Bind calculation
        def calc(event=None):
            try:
                q = int(qty.get() or 0)
                p = int(price.get().replace(',', '').replace('،', '') or 0)
                t = q * p
                total.config(state='normal')
                total.delete(0, tk.END)
                total.insert(0, self.format_num(t))
                total.config(state='readonly')
                self.calculate()
            except:
                pass
                
        qty.bind('<KeyRelease>', calc)
        price.bind('<KeyRelease>', calc)
        
        # Format price with separator
        def format_p(event=None):
            try:
                val = price.get().replace(',', '').replace('،', '')
                if val.isdigit():
                    price.delete(0, tk.END)
                    price.insert(0, self.format_num(int(val)))
            except:
                pass
        price.bind('<FocusOut>', format_p)
        
        self.items.append({'frame': frame, 'name': name, 'qty': qty, 
                          'price': price, 'total': total})
        name.focus()
        
    def format_num(self, num):
        return f"{num:,}".replace(',', '،')
        
    def delete_row(self, frame):
        frame.destroy()
        self.items = [i for i in self.items if i['frame'] != frame]
        self.calculate()
        
    def calculate(self):
        total = 0
        for item in self.items:
            try:
                q = int(item['qty'].get() or 0)
                p = int(item['price'].get().replace(',', '').replace('،', '') or 0)
                t = q * p
                total += t
                item['total'].config(state='normal')
                item['total'].delete(0, tk.END)
                item['total'].insert(0, self.format_num(t))
                item['total'].config(state='readonly')
            except:
                pass
                
        self.total_amount.config(text=f"{self.format_num(total)} تومان")
        self.total_words.config(text=f"{self.num_to_words(total)} تومان")
        
    def num_to_words(self, num):
        if num == 0:
            return "صفر"
            
        ones = ['', 'یک', 'دو', 'سه', 'چهار', 'پنج', 'شش', 'هفت', 'هشت', 'نه']
        teens = ['ده', 'یازده', 'دوازده', 'سیزده', 'چهارده', 'پانزده', 
                'شانزده', 'هفده', 'هجده', 'نوزده']
        tens = ['', '', 'بیست', 'سی', 'چهل', 'پنجاه', 'شصت', 'هفتاد', 'هشتاد', 'نود']
        hundreds = ['', 'یکصد', 'دویست', 'سیصد', 'چهارصد', 'پانصد', 
                   'ششصد', 'هفتصد', 'هشتصد', 'نهصد']
        
        def convert_less_than_thousand(n):
            if n == 0:
                return ""
            res = ""
            h = n // 100
            t = (n % 100) // 10
            o = n % 10
            
            if h > 0:
                res += hundreds[h] + " و "
            if t == 1:
                res += teens[o] + " و "
            elif t > 1:
                res += tens[t]
                if o > 0:
                    res += " و " + ones[o]
                else:
                    res += " و "
            elif o > 0:
                res += ones[o] + " و "
            return res.rstrip(" و ")
            
        result = ""
        billions = num // 1000000000
        millions = (num % 1000000000) // 1000000
        thousands = (num % 1000000) // 1000
        remainder = num % 1000
        
        if billions > 0:
            result += convert_less_than_thousand(billions) + " میلیارد و "
        if millions > 0:
            result += convert_less_than_thousand(millions) + " میلیون و "
        if thousands > 0:
            result += convert_less_than_thousand(thousands) + " هزار و "
        if remainder > 0:
            result += convert_less_than_thousand(remainder)
            
        return result.rstrip(" و ")
        
    def clear_all(self):
        if messagebox.askyesno("تأیید", "پاک شود؟"):
            for item in self.items:
                item['frame'].destroy()
            self.items = []
            self.add_item_row()
            self.calculate()
            
    def export(self, format_type):
        if not self.items:
            messagebox.showwarning("خطا", "حداقل یک کالا وارد کنید")
            return
            
        self.calculate()
        
        if format_type == 'pdf':
            self.export_pdf()
        elif format_type == 'excel':
            self.export_excel()
        elif format_type == 'word':
            self.export_word()
            
    def export_pdf(self):
        path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not path:
            return
            
        try:
            page = self.page_sizes[self.page_size.get()]
            c = canvas.Canvas(path, pagesize=page)
            w, h = page
            
            font = 'Helvetica'
            try:
                for f in ['B Nazanin', 'Tahoma', 'Arial']:
                    try:
                        pdfmetrics.registerFont(TTFont(f, f'C:/Windows/Fonts/{f}.ttf'))
                        font = f
                        break
                    except:
                        continue
            except:
                pass
                
            y = h - 2*cm
            
            # Logo
            if self.logo_path and os.path.exists(self.logo_path):
                try:
                    c.drawImage(self.logo_path, w - 4*cm, y - 2*cm, width=3*cm, height=3*cm, preserveAspectRatio=True)
                except:
                    pass
                    
            # Shop info
            c.setFont(font, 16)
            c.drawCentredString(w/2, y, self.persian(self.shop_name.get()))
            
            c.setFont(font, 10)
            y -= 0.8*cm
            c.drawCentredString(w/2, y, self.persian(self.shop_address.get('1.0', 'end-1c')))
            y -= 0.6*cm
            c.drawCentredString(w/2, y, self.persian(f"تلفن: {self.shop_phone.get()}"))
            
            # Customer info
            y -= 1.5*cm
            c.setFont(font, 11)
            c.drawRightString(w - 2*cm, y, self.persian(f"شماره: {self.invoice_num.get()}"))
            c.drawString(2*cm, y, self.persian(f"تاریخ: {self.date.get()}"))
            
            y -= 0.8*cm
            c.drawRightString(w - 2*cm, y, self.persian(f"خریدار: {self.customer_name.get()}"))
            c.drawString(2*cm, y, self.persian(f"تلفن: {self.customer_phone.get()}"))
            
            # Table
            y -= 1.2*cm
            data = [['ردیف', 'نام کالا', 'تعداد', 'قیمت', 'جمع']]
            
            total = 0
            for i, item in enumerate(self.items, 1):
                try:
                    n = item['name'].get()
                    q = int(item['qty'].get() or 0)
                    p = int(item['price'].get().replace(',', '').replace('،', '') or 0)
                    t = q * p
                    total += t
                    data.append([str(i), n, str(q), self.format_num(p), self.format_num(t)])
                except:
                    pass
                    
            data.append(['', '', '', 'جمع:', self.format_num(total)])
            
            col_w = [1.5*cm, 6*cm, 2*cm, 3*cm, 3*cm]
            if page == A5:
                col_w = [1.2*cm, 4*cm, 1.5*cm, 2.5*cm, 2.5*cm]
            elif page == A6:
                col_w = [1*cm, 3*cm, 1.2*cm, 2*cm, 2*cm]
                
            table = Table(data, colWidths=col_w)
            table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0284c7')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), font),
                ('FONTSIZE', (0, 0), (-1, 0), 11),
                ('GRID', (0, 0), (-1, -1), 1, colors.black),
                ('FONTNAME', (0, 1), (-1, -1), font),
                ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#e2e8f0')),
            ]))
            
            table.wrapOn(c, w, h)
            table.drawOn(c, 2*cm, y - len(data)*0.7*cm)
            
            # Total words
            y = y - len(data)*0.7*cm - 1*cm
            c.setFont(font, 11)
            c.drawRightString(w - 2*cm, y, self.persian(f"جمع به حروف: {self.num_to_words(total)} تومان"))
            
            # Footer
            c.setFont(font, 9)
            c.drawCentredString(w/2, 2*cm, self.persian("با تشکر از خرید شما"))
            
            c.save()
            messagebox.showinfo("موفق", f"PDF ذخیره شد:\n{path}")
            
        except Exception as e:
            messagebox.showerror("خطا", str(e))
            
    def export_excel(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
            
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "فاکتور"
            ws.sheet_view.rightToLeft = True
            
            header_fill = PatternFill(start_color='0284c7', end_color='0284c7', fill_type='solid')
            header_font = Font(color='FFFFFF', bold=True, size=12)
            total_fill = PatternFill(start_color='e2e8f0', end_color='e2e8f0', fill_type='solid')
            
            ws['A1'] = self.shop_name.get()
            ws['A1'].font = Font(bold=True, size=14)
            ws['A2'] = self.shop_address.get('1.0', 'end-1c')
            ws['A3'] = f"تلفن: {self.shop_phone.get()}"
            
            ws['A5'] = f"شماره فاکتور: {self.invoice_num.get()}"
            ws['D5'] = f"تاریخ: {self.date.get()}"
            ws['A6'] = f"خریدار: {self.customer_name.get()}"
            ws['D6'] = f"تلفن: {self.customer_phone.get()}"
            
            headers = ['ردیف', 'نام کالا', 'تعداد', 'قیمت واحد', 'جمع']
            for col, h in enumerate(headers, 1):
                cell = ws.cell(row=8, column=col, value=h)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center')
                
            row = 9
            total = 0
            for i, item in enumerate(self.items, 1):
                try:
                    n = item['name'].get()
                    q = int(item['qty'].get() or 0)
                    p = int(item['price'].get().replace(',', '').replace('،', '') or 0)
                    t = q * p
                    total += t
                    
                    ws.cell(row=row, column=1, value=i).alignment = Alignment(horizontal='center')
                    ws.cell(row=row, column=2, value=n)
                    ws.cell(row=row, column=3, value=q).alignment = Alignment(horizontal='center')
                    ws.cell(row=row, column=4, value=p).alignment = Alignment(horizontal='center')
                    ws.cell(row=row, column=5, value=t).alignment = Alignment(horizontal='center')
                    row += 1
                except:
                    pass
                    
            ws.cell(row=row, column=4, value="جمع کل:").font = Font(bold=True)
            ws.cell(row=row, column=5, value=total).font = Font(bold=True)
            ws.cell(row=row, column=4).fill = total_fill
            ws.cell(row=row, column=5).fill = total_fill
            
            ws.cell(row=row+1, column=1, value=f"جمع به حروف: {self.num_to_words(total)} تومان")
            ws.cell(row=row+1, column=1).font = Font(italic=True)
            
            ws.column_dimensions['A'].width = 8
            ws.column_dimensions['B'].width = 30
            ws.column_dimensions['C'].width = 10
            ws.column_dimensions['D'].width = 15
            ws.column_dimensions['E'].width = 15
            
            wb.save(path)
            messagebox.showinfo("موفق", f"Excel ذخیره شد:\n{path}")
            
        except Exception as e:
            messagebox.showerror("خطا", str(e))
            
    def export_word(self):
        path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word", "*.docx")])
        if not path:
            return
            
        try:
            doc = Document()
            doc.styles['Normal'].font.name = 'B Nazanin'
            doc.styles['Normal'].font.size = Pt(12)
            
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(self.shop_name.get())
            run.bold = True
            run.font.size = Pt(16)
            
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(self.shop_address.get('1.0', 'end-1c'))
            
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(f"تلفن: {self.shop_phone.get()}")
            
            if self.logo_path and os.path.exists(self.logo_path):
                try:
                    doc.add_picture(self.logo_path, width=Inches(1.5))
                    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
                except:
                    pass
                    
            doc.add_paragraph()
            
            table = doc.add_table(rows=2, cols=2)
            table.style = 'Table Grid'
            table.rows[0].cells[0].text = f"شماره فاکتور: {self.invoice_num.get()}"
            table.rows[0].cells[1].text = f"تاریخ: {self.date.get()}"
            table.rows[1].cells[0].text = f"خریدار: {self.customer_name.get()}"
            table.rows[1].cells[1].text = f"تلفن: {self.customer_phone.get()}"
            
            doc.add_paragraph()
            
            items_table = doc.add_table(rows=len(self.items)+2, cols=5)
            items_table.style = 'Table Grid'
            
            headers = ['ردیف', 'نام کالا', 'تعداد', 'قیمت واحد', 'جمع']
            for i, h in enumerate(headers):
                cell = items_table.rows[0].cells[i]
                cell.text = h
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                
            total = 0
            for i, item in enumerate(self.items, 1):
                try:
                    n = item['name'].get()
                    q = int(item['qty'].get() or 0)
                    p = int(item['price'].get().replace(',', '').replace('،', '') or 0)
                    t = q * p
                    total += t
                    
                    row = items_table.rows[i]
                    row.cells[0].text = str(i)
                    row.cells[1].text = n
                    row.cells[2].text = str(q)
                    row.cells[3].text = self.format_num(p)
                    row.cells[4].text = self.format_num(t)
                    
                    for cell in row.cells:
                        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                except:
                    pass
                    
            last_row = items_table.rows[-1]
            last_row.cells[3].text = "جمع کل:"
            last_row.cells[4].text = self.format_num(total)
            last_row.cells[3].paragraphs[0].runs[0].bold = True
            last_row.cells[4].paragraphs[0].runs[0].bold = True
            
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.add_run(f"جمع به حروف: {self.num_to_words(total)} تومان").italic = True
            
            doc.add_paragraph()
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run("با تشکر از خرید شما")
            
            doc.save(path)
            messagebox.showinfo("موفق", f"Word ذخیره شد:\n{path}")
            
        except Exception as e:
            messagebox.showerror("خطا", str(e))
            
    def persian(self, text):
        try:
            return get_display(arabic_reshaper.reshape(str(text)))
        except:
            return str(text)

if __name__ == "__main__":
    root = tk.Tk()
    app = SimpleInvoiceApp(root)
    root.mainloop()