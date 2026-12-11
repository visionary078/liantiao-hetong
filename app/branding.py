"""使用提供的问造社原图，仅用于软件界面和应用图标。"""
from PIL import Image, ImageTk
from tkinter import ttk
from app_paths import bundle_dir

BRAND = '问造社'


def logo_path():
    return bundle_dir() / 'assets' / 'wenzaoshe.png'


def logo_image(master, size=(140, 80)):
    with Image.open(logo_path()) as source:
        picture = source.convert('RGBA')
        picture.thumbnail(size, Image.Resampling.LANCZOS)
        return ImageTk.PhotoImage(picture, master=master)


def apply_icon(window):
    window._brand_icon = logo_image(window, (128, 128))
    window.iconphoto(True, window._brand_icon)


def brand_header(parent, compact=False):
    row = ttk.Frame(parent)
    row.pack(fill='x', pady=(0, 6))
    photo = logo_image(row, (112, 64) if compact else (196, 110))
    label = ttk.Label(row, image=photo)
    label.image = photo
    label.pack(side='left', padx=(0, 12))
    text = ttk.Frame(row)
    text.pack(side='left', fill='x', expand=True)
    ttk.Label(text, text='联条合同', font=('Microsoft YaHei', 13, 'bold')).pack(anchor='w')
    ttk.Label(text, text='问造社 · 财务效率工具', foreground='#07566a', font=('Microsoft YaHei', 9)).pack(anchor='w', pady=(4, 0))
    return row
