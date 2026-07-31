import os
import sqlite3
import pyotp
import qrcode
import io
import base64
import pandas as pd
from openpyxl.styles import Border, Side
from flask import (
    Flask, redirect, render_template_string, request, 
    url_for, session, send_file, flash, get_flashed_messages
)
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.secret_key = 'kunci_rahasia_keuangan_anda_super_aman'
app.config['UPLOAD_FOLDER'] = 'static/uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

DB_PATH = 'keuangan.db'

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

# ----------------- KAMUS TERJEMAHAN MULTI-BAHASA -----------------
TRANSLATIONS = {
    'Indonesia': {
        'dashboard': 'Dashboard',
        'pengeluaran': '+ Pengeluaran',
        'income': '+ Income',
        'laporan': 'Laporan',
        'pengaturan': 'Pengaturan',
        'export_excel': 'Export to Excel',
        'logout': 'Logout',
        'welcome': 'Selamat Datang',
        'total_income': 'Total Passive Income',
        'total_keluar': 'Total Pengeluaran',
        'sisa_saldo': 'Sisa Saldo Bersih',
        'grafik_ringkasan': 'Grafik Ringkasan Finansial',
        'income_terakhir': 'Passive Income Terakhir',
        'keluar_terakhir': 'Pengeluaran Terakhir',
        'tanggal': 'Tanggal',
        'kategori': 'Kategori',
        'keterangan': 'Keterangan',
        'jumlah': 'Jumlah',
        'aksi': 'Aksi',
        'simpan': 'Simpan',
        'batal': 'Batal',
        'edit': 'Edit',
        'hapus': 'Hapus',
        'tambah_pengeluaran': 'Tambah Pengeluaran',
        'tambah_income': 'Tambah Passive Income',
        'simpan_pengeluaran': 'Simpan Pengeluaran',
        'simpan_income': 'Simpan Income',
        'filter_laporan': 'Filter Laporan Berdasarkan Bulan',
        'pilih_bulan': 'Pilih Bulan',
        'terapkan_filter': 'Terapkan Filter',
        'reset_filter': 'Reset Filter',
        'ringkasan_keuangan': 'Ringkasan Keuangan & Persentase',
        'selisih_bersih': 'Selisih (Bersih)',
        'grafik_pie': 'Grafik Pie Persentase Keuangan',
        'riwayat_income': 'Riwayat Passive Income',
        'riwayat_pengeluaran': 'Riwayat Pengeluaran',
        'tampilkan_semua_income': 'Tampilkan Semua Income',
        'tampilkan_semua_keluar': 'Tampilkan Semua Pengeluaran',
        'menu_pengaturan': 'Menu Pengaturan Aplikasi',
        'profil_tampilan': 'Informasi Profil & Tampilan',
        'nama_lengkap': 'Nama Lengkap',
        'email': 'Email',
        'no_hp': 'No HP',
        'biodata': 'Biodata',
        'ubah_foto': 'Ubah Foto Profil',
        'ganti_password': 'Ganti Password',
        'pass_lama': 'Password Lama',
        'pass_baru': 'Password Baru',
        'pass_konfirm': 'Verifikasi Password Baru',
        'pengaturan_bahasa': 'Pengaturan Bahasa',
        'pilih_bahasa': 'Pilih Bahasa Aplikasi',
        'verifikasi_2fa': 'Verifikasi 2 Langkah (Google Authenticator)',
        'aktifkan_2fa': 'Aktifkan Verifikasi 2 Langkah',
        'ganti_bg': 'Ganti Background Aplikasi',
        'upload_bg': 'Upload Foto Background Baru',
        'simpan_semua': '💾 Simpan Semua Pengaturan'
    },
    'Inggris': {
        'dashboard': 'Dashboard',
        'pengeluaran': '+ Expense',
        'income': '+ Income',
        'laporan': 'Reports',
        'pengaturan': 'Settings',
        'export_excel': 'Export to Excel',
        'logout': 'Logout',
        'welcome': 'Welcome',
        'total_income': 'Total Passive Income',
        'total_keluar': 'Total Expenses',
        'sisa_saldo': 'Net Remaining Balance',
        'grafik_ringkasan': 'Financial Summary Chart',
        'income_terakhir': 'Recent Passive Income',
        'keluar_terakhir': 'Recent Expenses',
        'tanggal': 'Date',
        'kategori': 'Category',
        'keterangan': 'Description',
        'jumlah': 'Amount',
        'aksi': 'Action',
        'simpan': 'Save',
        'batal': 'Cancel',
        'edit': 'Edit',
        'hapus': 'Delete',
        'tambah_pengeluaran': 'Add Expense',
        'tambah_income': 'Add Passive Income',
        'simpan_pengeluaran': 'Save Expense',
        'simpan_income': 'Save Income',
        'filter_laporan': 'Filter Reports By Month',
        'pilih_bulan': 'Select Month',
        'terapkan_filter': 'Apply Filter',
        'reset_filter': 'Reset Filter',
        'ringkasan_keuangan': 'Financial Summary & Percentages',
        'selisih_bersih': 'Net Difference',
        'grafik_pie': 'Financial Percentage Pie Chart',
        'riwayat_income': 'Passive Income History',
        'riwayat_pengeluaran': 'Expense History',
        'tampilkan_semua_income': 'Show All Income',
        'tampilkan_semua_keluar': 'Show All Expenses',
        'menu_pengaturan': 'Application Settings Menu',
        'profil_tampilan': 'Profile & Appearance Info',
        'nama_lengkap': 'Full Name',
        'email': 'Email',
        'no_hp': 'Phone Number',
        'biodata': 'Biography',
        'ubah_foto': 'Change Profile Picture',
        'ganti_password': 'Change Password',
        'pass_lama': 'Old Password',
        'pass_baru': 'New Password',
        'pass_konfirm': 'Confirm New Password',
        'pengaturan_bahasa': 'Language Settings',
        'pilih_bahasa': 'Select App Language',
        'verifikasi_2fa': '2-Step Verification (Google Authenticator)',
        'aktifkan_2fa': 'Enable 2-Step Verification',
        'ganti_bg': 'Change App Background',
        'upload_bg': 'Upload New Background Photo',
        'simpan_semua': '💾 Save All Settings'
    },
    'Spanyol': {
        'dashboard': 'Tablero',
        'pengeluaran': '+ Gastos',
        'income': '+ Ingresos',
        'laporan': 'Informes',
        'pengaturan': 'Configuración',
        'export_excel': 'Exportar a Excel',
        'logout': 'Cerrar sesión',
        'welcome': 'Bienvenido',
        'total_income': 'Ingresos Pasivos Totales',
        'total_keluar': 'Gastos Totales',
        'sisa_saldo': 'Saldo Neto Restante',
        'grafik_ringkasan': 'Gráfico de Resumen Financiero',
        'income_terakhir': 'Ingresos Pasivos Recientes',
        'keluar_terakhir': 'Gastos Recientes',
        'tanggal': 'Fecha',
        'kategori': 'Categoría',
        'keterangan': 'Descripción',
        'jumlah': 'Monto',
        'aksi': 'Acción',
        'simpan': 'Guardar',
        'batal': 'Cancelar',
        'edit': 'Editar',
        'hapus': 'Eliminar',
        'tambah_pengeluaran': 'Agregar Gasto',
        'tambah_income': 'Agregar Ingreso Pasivo',
        'simpan_pengeluaran': 'Guardar Gasto',
        'simpan_income': 'Guardar Ingreso',
        'filter_laporan': 'Filtrar Informes por Mes',
        'pilih_bulan': 'Seleccionar Mes',
        'terapkan_filter': 'Aplicar Filtro',
        'reset_filter': 'Restablecer Filtro',
        'ringkasan_keuangan': 'Resumen Financiero y Porcentajes',
        'selisih_bersih': 'Diferencia Neta',
        'grafik_pie': 'Gráfico Circular de Porcentajes',
        'riwayat_income': 'Historial de Ingresos Pasivos',
        'riwayat_pengeluaran': 'Historial de Gastos',
        'tampilkan_semua_income': 'Mostrar Todos los Ingresos',
        'tampilkan_semua_keluar': 'Mostrar Todos los Gastos',
        'menu_pengaturan': 'Menú de Configuración de la Aplicación',
        'profil_tampilan': 'Información de Perfil y Apariencia',
        'nama_lengkap': 'Nombre Completo',
        'email': 'Correo electrónico',
        'no_hp': 'Número de Teléfono',
        'biodata': 'Biografía',
        'ubah_foto': 'Cambiar Foto de Perfil',
        'ganti_password': 'Cambiar Contraseña',
        'pass_lama': 'Contraseña Antigua',
        'pass_baru': 'Nueva Contraseña',
        'pass_konfirm': 'Confirmar Nueva Contraseña',
        'pengaturan_bahasa': 'Configuración de Idioma',
        'pilih_bahasa': 'Seleccionar Idioma de la Aplicación',
        'verifikasi_2fa': 'Verificación en 2 Pasos',
        'aktifkan_2fa': 'Habilitar Verificación en 2 Pasos',
        'ganti_bg': 'Cambiar Fondo de la Aplicación',
        'upload_bg': 'Subir Nueva Foto de Fondo',
        'simpan_semua': '💾 Guardar Toda la Configuración'
    },
    'Arab': {
        'dashboard': 'لوحة القيادة',
        'pengeluaran': '+ المصاريف',
        'income': '+ الدخل',
        'laporan': 'التقارير',
        'pengaturan': 'الإعدادات',
        'export_excel': 'تصدير إلى إكسل',
        'logout': 'تسجيل الخروج',
        'welcome': 'أهلاً بك',
        'total_income': 'إجمالي الدخل السلبي',
        'total_keluar': 'إجمالي المصاريف',
        'sisa_saldo': 'الرصيد الصافي المتبقي',
        'grafik_ringkasan': 'مخطط الملخص المالي',
        'income_terakhir': 'الدخل السلبي الأخير',
        'keluar_terakhir': 'المصاريف الأخيرة',
        'tanggal': 'التاريخ',
        'kategori': 'الفئة',
        'keterangan': 'الوصف',
        'jumlah': 'المبلغ',
        'aksi': 'الإجراء',
        'simpan': 'حفظ',
        'batal': 'إلغاء',
        'edit': 'تعديل',
        'hapus': 'حذف',
        'tambah_pengeluaran': 'إضافة مصروف',
        'tambah_income': 'إضافة دخل سلبي',
        'simpan_pengeluaran': 'حفظ المصروف',
        'simpan_income': 'حفظ الدخل',
        'filter_laporan': 'تصفية التقارير حسب الشهر',
        'pilih_bulan': 'اختر الشهر',
        'terapkan_filter': 'تطبيق التصفية',
        'reset_filter': 'إعادة تعيين التصفية',
        'ringkasan_keuangan': 'الملخص المالي والنسب المئوية',
        'selisih_bersih': 'الفرق الصافي',
        'grafik_pie': 'مخطط دائري للنسب المئوية',
        'riwayat_income': 'سجل الدخل السلبي',
        'riwayat_pengeluaran': 'سجل المصاريف',
        'tampilkan_semua_income': 'إظهار كل الدخل',
        'tampilkan_semua_keluar': 'إظهار كل المصاريف',
        'menu_pengaturan': 'قائمة إعدادات التطبيق',
        'profil_tampilan': 'معلومات الملف الشخصي والمظهر',
        'nama_lengkap': 'الاسم الكامل',
        'email': 'البريد الإلكتروني',
        'no_hp': 'رقم الهاتف',
        'biodata': 'السيرة الذاتية',
        'ubah_foto': 'تغيير صورة الملف الشخصي',
        'ganti_password': 'تغيير كلمة المرور',
        'pass_lama': 'كلمة المرور القديمة',
        'pass_baru': 'كلمة المرور الجديدة',
        'pass_konfirm': 'تأكيد كلمة المرور الجديدة',
        'pengaturan_bahasa': 'إعدادات اللغة',
        'pilih_bahasa': 'اختر لغة التطبيق',
        'verifikasi_2fa': 'التحقق بخطوتين',
        'aktifkan_2fa': 'تمكين التحقق بخطوتين',
        'ganti_bg': 'تغيير خلفية التطبيق',
        'upload_bg': 'تحميل صورة خلفية جديدة',
        'simpan_semua': '💾 حفظ كل الإعدادات'
    },
    'Rusia': {
        'dashboard': 'Панель приборов',
        'pengeluaran': '+ Расходы',
        'income': '+ Доход',
        'laporan': 'Отчеты',
        'pengaturan': 'Настройки',
        'export_excel': 'Экспорт в Excel',
        'logout': 'Выйти',
        'welcome': 'Добро пожаловать',
        'total_income': 'Всего пассивного дохода',
        'total_keluar': 'Всего расходов',
        'sisa_saldo': 'Чистый остаток средств',
        'grafik_ringkasan': 'График финансовой сводки',
        'income_terakhir': 'Последний пассивный доход',
        'keluar_terakhir': 'Последние расходы',
        'tanggal': 'Дата',
        'kategori': 'Категория',
        'keterangan': 'Описание',
        'jumlah': 'Сумма',
        'aksi': 'Действие',
        'simpan': 'Сохранить',
        'batal': 'Отмена',
        'edit': 'Редактировать',
        'hapus': 'Удалить',
        'tambah_pengeluaran': 'Добавить расход',
        'tambah_income': 'Добавить доход',
        'simpan_pengeluaran': 'Сохранить расход',
        'simpan_income': 'Сохранить доход',
        'filter_laporan': 'Фильтр отчетов по месяцам',
        'pilih_bulan': 'Выберите месяц',
        'terapkan_filter': 'Применить фильтр',
        'reset_filter': 'Сбросить фильтр',
        'ringkasan_keuangan': 'Финансовая сводка и проценты',
        'selisih_bersih': 'Чистая разница',
        'grafik_pie': 'Круговая диаграмма процентов',
        'riwayat_income': 'История пассивного дохода',
        'riwayat_pengeluaran': 'История расходов',
        'tampilkan_semua_income': 'Показать весь доход',
        'tampilkan_semua_keluar': 'Показать все расходы',
        'menu_pengaturan': 'Меню настроек приложения',
        'profil_tampilan': 'Информация о профиле',
        'nama_lengkap': 'Полное имя',
        'email': 'Эл. почта',
        'no_hp': 'Номер телефона',
        'biodata': 'Биография',
        'ubah_foto': 'Изменить фото профиля',
        'ganti_password': 'Изменить пароль',
        'pass_lama': 'Старый пароль',
        'pass_baru': 'Новый пароль',
        'pass_konfirm': 'Подтвердите новый пароль',
        'pengaturan_bahasa': 'Настройки языка',
        'pilih_bahasa': 'Выберите язык приложения',
        'verifikasi_2fa': 'Двухэтапная верификация',
        'aktifkan_2fa': 'Включить двухэтапную верификацию',
        'ganti_bg': 'Изменить фон приложения',
        'upload_bg': 'Загрузить новое фоновое фото',
        'simpan_semua': '💾 Сохранить все настройки'
    }
}

def get_user_profil():
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM profil WHERE id=1")
        return cursor.fetchone()

def t(key):
    user = get_user_profil()
    lang = user['bahasa'] if user and 'bahasa' in user.keys() and user['bahasa'] in TRANSLATIONS else 'Indonesia'
    return TRANSLATIONS[lang].get(key, TRANSLATIONS['Indonesia'].get(key, key))

# ----------------- DATABASE SETUP -----------------
def init_db():
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS profil (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nama_lengkap TEXT,
                email TEXT,
                no_hp TEXT,
                biodata TEXT,
                password TEXT,
                foto_profil TEXT,
                bahasa TEXT DEFAULT 'Indonesia',
                two_fa INTEGER DEFAULT 0,
                secret_2fa TEXT DEFAULT 'JBSWY3DPEHPK3PXP',
                background TEXT DEFAULT ''
            )
        ''')
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pengeluaran (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tanggal TEXT,
                kategori TEXT,
                keterangan TEXT,
                jumlah REAL,
                bulan TEXT
            )
        ''')
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS passive_income (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tanggal TEXT,
                kategori TEXT,
                keterangan TEXT,
                jumlah REAL,
                bulan TEXT
            )
        ''')
        
        for table in ['pengeluaran', 'passive_income', 'profil']:
            for col, col_type in [
                ("bahasa", "TEXT DEFAULT 'Indonesia'"),
                ("two_fa", "INTEGER DEFAULT 0"),
                ("secret_2fa", "TEXT DEFAULT 'JBSWY3DPEHPK3PXP'"),
                ("background", "TEXT DEFAULT ''"),
                ("bulan", "TEXT")
            ]:
                try:
                    cursor.execute(f"ALTER TABLE {table} ADD COLUMN {col} {col_type}")
                except sqlite3.OperationalError:
                    pass
        
        cursor.execute("SELECT COUNT(*) FROM profil")
        if cursor.fetchone()[0] == 0:
            hashed_pass = generate_password_hash('admin123')
            cursor.execute('''
                INSERT INTO profil (nama_lengkap, email, no_hp, biodata, password, foto_profil, bahasa, two_fa, secret_2fa, background)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', ('KHAERUL ANWARRUDIN', 'admin@keuangan.com', '081234567890', 'Kelola keuangan dengan bijak setiap hari.', hashed_pass, 'https://images.unsplash.com/photo-1534528741775-53994a69daeb?w=150', 'Indonesia', 0, 'JBSWY3DPEHPK3PXP', ''))

init_db()

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in {'png', 'jpg', 'jpeg', 'gif'}

def get_dynamic_bg():
    user = get_user_profil()
    bg_val = user['background'] if user and 'background' in user.keys() else ''
    if bg_val:
        bg_url = bg_val if bg_val.startswith('http') else url_for('static', filename='uploads/' + bg_val)
        return f"background: linear-gradient(rgba(30, 30, 47, 0.85), rgba(17, 17, 25, 0.9)), url('{bg_url}') no-repeat center center fixed; background-size: cover;"
    else:
        return "background: linear-gradient(135deg, #1e1e2f 0%, #2a2a40 50%, #111119 100%);"

GLASS_CARD_STYLE = """
    background: rgba(255, 255, 255, 0.07);
    backdrop-filter: blur(12px);
    -webkit-backdrop-filter: blur(12px);
    border: 1px solid rgba(255, 255, 255, 0.15);
    border-radius: 12px;
    padding: 25px;
    box-shadow: 0 8px 32px 0 rgba(0, 0, 0, 0.37);
    color: #ffffff;
"""

def get_sidebar(active_page=''):
    foto_db = session.get('foto_profil')
    if not foto_db:
        user = get_user_profil()
        foto_db = user['foto_profil'] if user and user['foto_profil'] else 'https://images.unsplash.com/photo-1534528741775-53994a69daeb?w=150'
    
    foto_sidebar_url = foto_db if foto_db.startswith('http') else url_for('static', filename='uploads/' + foto_db)
    
    nama_db = session.get('nama_lengkap')
    if not nama_db:
        user = get_user_profil()
        nama_db = user['nama_lengkap'] if user else 'KHAERUL ANWARRUDIN'

    active_dash = "#d4af37" if active_page=='dashboard' else "transparent"
    bg_dash = "rgba(212,175,55,0.1)" if active_page=='dashboard' else "transparent"
    
    active_keluar = "#d4af37" if active_page=='pengeluaran' else "transparent"
    bg_keluar = "rgba(212,175,55,0.1)" if active_page=='pengeluaran' else "transparent"
    
    active_masuk = "#d4af37" if active_page=='income' else "transparent"
    bg_masuk = "rgba(212,175,55,0.1)" if active_page=='income' else "transparent"
    
    active_laporan = "#d4af37" if active_page=='laporan' else "transparent"
    bg_laporan = "rgba(212,175,55,0.1)" if active_page=='laporan' else "transparent"

    active_setting = "#d4af37" if active_page=='pengaturan' else "transparent"
    bg_setting = "rgba(212,175,55,0.1)" if active_page=='pengaturan' else "transparent"

    return f"""
    <div id="sidebar" style="width: 260px; background: rgba(15, 15, 25, 0.85); backdrop-filter: blur(15px); border-right: 1px solid rgba(255,255,255,0.1); display: flex; flex-direction: column; transition: all 0.3s ease; position: fixed; height: 100vh; z-index: 1000; left: 0; top: 0;">
        <div style="padding: 20px; font-weight: bold; font-size: 15px; color: #d4af37; border-bottom: 1px solid rgba(255,255,255,0.1); display: flex; align-items: center; gap: 12px;">
            <a href="/pengaturan" style="display: flex; align-items: center; gap: 12px; text-decoration: none; color: inherit;">
                <img src="{foto_sidebar_url}" style="width: 35px; height: 35px; border-radius: 50%; object-fit: cover; border: 2px solid #d4af37; cursor: pointer; transition: 0.2s;" title="Klik untuk Pengaturan">
            </a>
            <span style="overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">{nama_db}</span>
        </div>
        <div style="flex: 1; padding: 20px 0; overflow-y: auto;">
            <a href="/dashboard" style="display: block; padding: 12px 25px; color: #fff; text-decoration: none; font-weight: 500; border-left: 4px solid {active_dash}; background: {bg_dash}; transition: 0.2s;">📊 {t('dashboard')}</a>
            <a href="/tambah-pengeluaran" style="display: block; padding: 12px 25px; color: #fff; text-decoration: none; font-weight: 500; border-left: 4px solid {active_keluar}; background: {bg_keluar}; transition: 0.2s;">📉 {t('pengeluaran')}</a>
            <a href="/tambah-passive-income" style="display: block; padding: 12px 25px; color: #fff; text-decoration: none; font-weight: 500; border-left: 4px solid {active_masuk}; background: {bg_masuk}; transition: 0.2s;">📈 {t('income')}</a>
            <a href="/laporan" style="display: block; padding: 12px 25px; color: #fff; text-decoration: none; font-weight: 500; border-left: 4px solid {active_laporan}; background: {bg_laporan}; transition: 0.2s;">📑 {t('laporan')}</a>
            <a href="/pengaturan" style="display: block; padding: 12px 25px; color: #fff; text-decoration: none; font-weight: 500; border-left: 4px solid {active_setting}; background: {bg_setting}; transition: 0.2s;">⚙️ {t('pengaturan')}</a>
            <a href="/export-excel" style="display: block; padding: 12px 25px; color: #fff; text-decoration: none; font-weight: 500; transition: 0.2s;">📥 {t('export_excel')}</a>
        </div>
        <div style="padding: 20px; border-top: 1px solid rgba(255,255,255,0.1);">
            <a href="/logout" style="display: block; padding: 10px; text-align: center; background: rgba(255, 75, 75, 0.2); color: #ff9999; text-decoration: none; border-radius: 6px; font-weight: bold; border: 1px solid rgba(255,75,75,0.3);">{t('logout')}</a>
        </div>
    </div>
    <div id="main-content" style="flex: 1; margin-left: 260px; transition: margin-left 0.3s ease; display: flex; flex-direction: column; min-height: 100vh;">
        <header style="padding: 12px 30px; background: rgba(0,0,0,0.2); backdrop-filter: blur(10px); border-bottom: 1px solid rgba(255,255,255,0.1); display: flex; align-items: center; justify-content: space-between; position: sticky; top: 0; z-index: 999;">
            <button onclick="toggleSidebar()" style="background: rgba(255,255,255,0.1); border: 1px solid rgba(255,255,255,0.2); color: white; padding: 8px 12px; border-radius: 6px; cursor: pointer; font-size: 16px;">☰ Menu</button>
            <div style="display: flex; align-items: center; gap: 12px;">
                <span style="font-weight: 600; color: #d4af37; font-size: 14px;">{nama_db}</span>
                <a href="/pengaturan" style="text-decoration: none; display: flex; align-items: center;">
                    <img src="{foto_sidebar_url}" style="width: 35px; height: 35px; border-radius: 50%; object-fit: cover; border: 2px solid #d4af37; cursor: pointer; transition: 0.2s;" title="Klik untuk Pengaturan">
                </a>
            </div>
        </header>
        <div style="padding: 30px; flex: 1;">
    """ + """
    <script>
        let sidebarVisible = true;
        function toggleSidebar() {
            const sidebar = document.getElementById('sidebar');
            const mainContent = document.getElementById('main-content');
            if (sidebarVisible) {
                sidebar.style.transform = 'translateX(-100%)';
                mainContent.style.marginLeft = '0';
                sidebarVisible = false;
            } else {
                sidebar.style.transform = 'translateX(0)';
                mainContent.style.marginLeft = '260px';
                sidebarVisible = true;
            }
        }
    </script>
    """

@app.route('/', methods=['GET', 'POST'])
def login():
    step = request.args.get('step', 'credentials')
    
    if request.method == 'POST':
        if step == 'credentials':
            email = request.form['email']
            password = request.form['password']
            
            with get_db() as conn:
                cursor = conn.cursor()
                cursor.execute("SELECT * FROM profil WHERE email=?", (email,))
                user = cursor.fetchone()
            
            if user and check_password_hash(user['password'], password):
                if user['two_fa'] == 1:
                    session['pending_user_id'] = user['id']
                    return redirect(url_for('login', step='2fa'))
                else:
                    session['user_id'] = user['id']
                    session['nama_lengkap'] = user['nama_lengkap']
                    session['foto_profil'] = user['foto_profil']
                    return redirect(url_for('dashboard'))
            else:
                flash("Email atau Password salah!", "danger")
                
        elif step == '2fa':
            otp_code = request.form.get('otp_code', '')
            user_id = session.get('pending_user_id')
            
            if not user_id:
                return redirect(url_for('login'))
                
            with get_db() as conn:
                cursor = conn.cursor()
                cursor.execute("SELECT * FROM profil WHERE id=?", (user_id,))
                user = cursor.fetchone()
            
            if user:
                secret_key = user['secret_2fa']
                totp = pyotp.TOTP(secret_key)
                if totp.verify(otp_code):
                    session['user_id'] = user['id']
                    session['nama_lengkap'] = user['nama_lengkap']
                    session['foto_profil'] = user['foto_profil']
                    session.pop('pending_user_id', None)
                    return redirect(url_for('dashboard'))
                else:
                    flash("Kode Google Authenticator Salah!", "danger")
                    step = '2fa'

    messages = get_flashed_messages(with_categories=True)
    pesan_html = ""
    for cat, msg in messages:
        pesan_html += f"<p style='color: #ffcccc; text-align: center; font-weight: bold; font-size: 14px;'>{msg}</p>"

    form_html = ""
    if step == 'credentials':
        form_html = f"""
            <form method="POST">
                <label>Email:</label>
                <input type="email" name="email" required placeholder="admin@keuangan.com">
                <label>Password:</label>
                <div class="password-container">
                    <input type="password" name="password" id="loginPassword" required placeholder="••••••••" style="margin-bottom:0; padding-right: 40px;">
                    <button type="button" class="eye-btn" onclick="toggleLoginPassword()">👁️</button>
                </div>
                <button type="submit" style="margin-top: 20px;">Masuk Aplikasi</button>
            </form>
        """
    else:
        form_html = f"""
            <form method="POST">
                <p style="text-align: center; color: #d4af37; font-size: 13px; margin-bottom: 15px;">Masukkan 6 digit kode dari aplikasi Google Authenticator Anda.</p>
                <label>Kode OTP (6 Digit):</label>
                <input type="text" name="otp_code" required placeholder="Contoh: 482910" maxlength="6" autofocus style="text-align: center; font-size: 18px; letter-spacing: 3px;">
                <button type="submit" style="margin-top: 10px; background-color: #d4af37; color: #111;">Verifikasi 2FA</button>
                <div style="text-align: center; margin-top: 15px;">
                    <a href="/" style="color: #aaa; font-size: 12px; text-decoration: none;">← Kembali ke Login</a>
                </div>
            </form>
        """

    return f"""
    <!DOCTYPE html>
    <html>
    <head><title>Login - KHAERUL ANWARRUDIN</title>
    <style>
        body {{ {get_dynamic_bg()} color: #f5f5f5; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; margin: 0; padding: 0; min-height: 100vh; display: flex; align-items: center; justify-content: center; }}
        .login-card {{ {GLASS_CARD_STYLE} width: 380px; border-top: 5px solid #d4af37; }}
        input {{ width: 100%; padding: 12px; margin-top: 8px; margin-bottom: 15px; border-radius: 6px; border: 1px solid rgba(255,255,255,0.4); box-sizing: border-box; background: rgba(255,255,255,0.85); color: #000; }}
        label {{ font-weight: bold; text-shadow: 1px 1px 2px #000; font-size: 14px; }}
        button {{ width: 100%; padding: 12px; background-color: #2e8b57; color: white; font-weight: bold; border: none; border-radius: 6px; cursor: pointer; transition: 0.3s; }}
        button:hover {{ background-color: #3cb371; }}
        .password-container {{ position: relative; width: 100%; }}
        .eye-btn {{ position: absolute; right: 12px; top: 50%; transform: translateY(-50%); background: none; border: none; cursor: pointer; font-size: 16px; padding: 0; color: #555; }}
    </style>
    </head>
    <body>
        <div class="login-card">
            <h2 style="margin-top:0; text-align:center; text-shadow: 1px 1px 2px #000; color: #d4af37;">KHAERUL ANWARRUDIN</h2>
            {pesan_html}
            {form_html}
        </div>
        <script>
            function toggleLoginPassword() {{
                const passInput = document.getElementById('loginPassword');
                passInput.type = passInput.type === 'password' ? 'text' : 'password';
            }}
        </script>
    </body>
    </html>
    """

@app.route('/dashboard')
def dashboard():
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    user = get_user_profil()
    with get_db() as conn:
        cursor = conn.cursor()
        
        cursor.execute("SELECT SUM(jumlah) AS total FROM pengeluaran")
        res_keluar = cursor.fetchone()
        total_keluar = res_keluar['total'] if res_keluar and res_keluar['total'] else 0
        
        cursor.execute("SELECT SUM(jumlah) AS total FROM passive_income")
        res_masuk = cursor.fetchone()
        total_masuk = res_masuk['total'] if res_masuk and res_masuk['total'] else 0
        
        cursor.execute("SELECT * FROM pengeluaran ORDER BY id DESC LIMIT 5")
        recent_keluar = cursor.fetchall()
        
        cursor.execute("SELECT * FROM passive_income ORDER BY id DESC LIMIT 5")
        recent_masuk = cursor.fetchall()
    
    sisa_saldo = total_masuk - total_keluar
    foto_user = user['foto_profil'] if user['foto_profil'].startswith('http') else url_for('static', filename='uploads/' + user['foto_profil'])
    
    rows_masuk_html = "".join([f"<tr><td>{r['tanggal']}</td><td>{r['kategori']}</td><td>{r['keterangan']}</td><td style='color:#ccffcc; font-weight:bold;'>Rp {r['jumlah']:,.0f}</td></tr>" for r in recent_masuk]) if recent_masuk else f"<tr><td colspan='4' style='text-align:center; color:#aaa;'>-</td></tr>"
    rows_keluar_html = "".join([f"<tr><td>{r['tanggal']}</td><td>{r['kategori']}</td><td>{r['keterangan']}</td><td style='color:#ffcccc; font-weight:bold;'>Rp {r['jumlah']:,.0f}</td></tr>" for r in recent_keluar]) if recent_keluar else f"<tr><td colspan='4' style='text-align:center; color:#aaa;'>-</td></tr>"

    status_2fa_str = "Active 🛡️" if user['two_fa'] == 1 else "Inactive ⚠️"

    return f"""
    <!DOCTYPE html>
    <html>
    <head><title>Dashboard - KHAERUL ANWARRUDIN</title>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <style>
        body {{ min-height: 100vh; display: flex; margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; color: #f5f5f5; {get_dynamic_bg()} }}
        .container {{ width: 100%; max-width: 1000px; margin: 0 auto; }}
        .card {{ {GLASS_CARD_STYLE} margin-bottom: 25px; border-top: 5px solid #d4af37; }}
        .stats-grid {{ display: flex; gap: 20px; margin-bottom: 25px; flex-wrap: wrap; }}
        .stat-box {{ {GLASS_CARD_STYLE} flex: 1; min-width: 200px; text-align: center; border-left: 4px solid #d4af37; }}
        table {{ width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 14px; }}
        th {{ background: rgba(0, 0, 0, 0.4); padding: 10px; text-align: left; border-bottom: 2px solid #d4af37; color: #d4af37; }}
        td {{ padding: 10px; border-bottom: 1px solid rgba(255,255,255,0.15); }}
    </style>
    </head>
    <body>
        {get_sidebar('dashboard')}
        <div class="container">
            <div class="card" style="display: flex; align-items: center; gap: 20px; flex-wrap: wrap;">
                <img src="{foto_user}" style="width: 80px; height: 80px; border-radius: 50%; object-fit: cover; border: 2px solid #d4af37;">
                <div>
                    <h2 style="margin:0; text-shadow: 1px 1px 2px #000;">{t('welcome')}, {user['nama_lengkap']}!</h2>
                    <p style="margin: 5px 0 0 0; color: #ddd; font-style: italic;">"{user['biodata']}"</p>
                    <p style="margin: 5px 0 0 0; font-size: 12px; color: #d4af37;">Language: {user['bahasa']} | 2FA: {status_2fa_str}</p>
                </div>
            </div>

            <div class="stats-grid">
                <div class="stat-box">
                    <p style="margin:0; font-size: 13px; color: #ccc;">{t('total_income')}</p>
                    <h3 style="margin: 8px 0 0 0; color: #ccffcc;">Rp {total_masuk:,.0f}</h3>
                </div>
                <div class="stat-box">
                    <p style="margin:0; font-size: 13px; color: #ccc;">{t('total_keluar')}</p>
                    <h3 style="margin: 8px 0 0 0; color: #ffcccc;">Rp {total_keluar:,.0f}</h3>
                </div>
                <div class="stat-box">
                    <p style="margin:0; font-size: 13px; color: #ccc;">{t('sisa_saldo')}</p>
                    <h3 style="margin: 8px 0 0 0; color: #ffeb3b;">Rp {sisa_saldo:,.0f}</h3>
                </div>
            </div>

            <div class="card">
                <h3 style="margin-top:0; color: #d4af37; text-align: center;">{t('grafik_ringkasan')}</h3>
                <div style="position: relative; height: 250px; width: 100%;">
                    <canvas id="financialChart"></canvas>
                </div>
            </div>

            <div class="card">
                <h3 style="margin-top:0; color: #d4af37;">{t('income_terakhir')}</h3>
                <table>
                    <tr><th>{t('tanggal')}</th><th>{t('kategori')}</th><th>{t('keterangan')}</th><th>{t('jumlah')}</th></tr>
                    {rows_masuk_html}
                </table>
            </div>

            <div class="card">
                <h3 style="margin-top:0; color: #d4af37;">{t('keluar_terakhir')}</h3>
                <table>
                    <tr><th>{t('tanggal')}</th><th>{t('kategori')}</th><th>{t('keterangan')}</th><th>{t('jumlah')}</th></tr>
                    {rows_keluar_html}
                </table>
            </div>
        </div>
        </div>
    </div>
    <script>
        const ctx = document.getElementById('financialChart').getContext('2d');
        const financialChart = new Chart(ctx, {{
            type: 'bar',
            data: {{
                labels: ['Income', 'Expenses', 'Net Balance'],
                datasets: [{{
                    label: 'Amount in IDR',
                    data: [{total_masuk}, {total_keluar}, {sisa_saldo}],
                    backgroundColor: [
                        'rgba(46, 139, 87, 0.6)',
                        'rgba(220, 20, 60, 0.6)',
                        'rgba(255, 215, 0, 0.6)'
                    ],
                    borderColor: [
                        'rgba(46, 139, 87, 1)',
                        'rgba(220, 20, 60, 1)',
                        'rgba(255, 215, 0, 1)'
                    ],
                    borderWidth: 1
                }}]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                plugins: {{
                    legend: {{ labels: {{ color: 'white' }} }}
                }},
                scales: {{
                    y: {{ ticks: {{ color: 'white' }}, grid: {{ color: 'rgba(255,255,255,0.1)' }} }},
                    x: {{ ticks: {{ color: 'white' }}, grid: {{ color: 'rgba(255,255,255,0.1)' }} }}
                }}
            }}
        }});
    </script>
    </body>
    </html>
    """

@app.route('/tambah-pengeluaran', methods=['GET', 'POST'])
def tambah_pengeluaran():
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    if request.method == 'POST':
        tanggal = request.form['tanggal']
        kategori = request.form['kategori']
        keterangan = request.form['keterangan']
        jumlah = float(request.form['jumlah'])
        bulan = tanggal.split('-')[1] if '-' in tanggal and len(tanggal.split('-')) >= 2 else '01'
        
        with get_db() as conn:
            cursor = conn.cursor()
            cursor.execute("INSERT INTO pengeluaran (tanggal, kategori, keterangan, jumlah, bulan) VALUES (?, ?, ?, ?, ?)",
                           (tanggal, kategori, keterangan, jumlah, bulan))
        
        flash("Data pengeluaran berhasil disimpan!", "success")

    messages = get_flashed_messages(with_categories=True)
    pesan_html = ""
    for cat, msg in messages:
        pesan_html += f"<p style='color: #ccffcc; text-align: center; font-weight: bold; text-shadow: 1px 1px 2px #000;'>{msg}</p>"
        
    return f"""
    <!DOCTYPE html>
    <html>
    <head><title>Tambah Pengeluaran - KHAERUL ANWARRUDIN</title>
    <style>
        body {{ min-height: 100vh; display: flex; margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; color: #f5f5f5; {get_dynamic_bg()} }}
        .card {{ {GLASS_CARD_STYLE} width: 100%; max-width: 450px; margin: 0 auto; border-top: 5px solid #d4af37; }}
        label {{ display: block; margin-top: 12px; font-weight: bold; text-shadow: 1px 1px 2px #000; }}
        input, select {{ width: 100%; padding: 10px; margin-top: 5px; border-radius: 4px; border: 1px solid rgba(255,255,255,0.4); box-sizing: border-box; background: rgba(255,255,255,0.85); color: #000; }}
        button {{ width: 100%; margin-top: 20px; padding: 10px; background-color: #2e8b57; color: white; font-weight: bold; border: none; border-radius: 4px; cursor: pointer; }}
    </style>
    </head>
    <body>
        {get_sidebar('pengeluaran')}
        <div class="card">
            <h2 style="margin-top:0; text-align:center; text-shadow: 1px 1px 2px #000;">{t('tambah_pengeluaran')}</h2>
            {pesan_html}
            <form method="POST">
                <label>{t('tanggal')}:</label><input type="date" name="tanggal" required>
                <label>{t('kategori')}:</label>
                <select name="kategori">
                    <option value="Makanan">Makanan & Minuman</option>
                    <option value="Transportasi">Transportasi</option>
                    <option value="Belanja">Belanja</option>
                    <option value="Tagihan">Tagihan & Cicilan</option>
                    <option value="Lainnya">Lainnya</option>
                </select>
                <label>{t('keterangan')}:</label><input type="text" name="keterangan" placeholder="...">
                <label>{t('jumlah')} (Rp):</label><input type="number" name="jumlah" required placeholder="50000">
                <button type="submit">{t('simpan_pengeluaran')}</button>
            </form>
        </div>
        </div>
    </div>
    </body>
    </html>
    """

@app.route('/tambah-passive-income', methods=['GET', 'POST'])
def tambah_passive_income():
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    if request.method == 'POST':
        tanggal = request.form['tanggal']
        kategori = request.form['kategori']
        keterangan = request.form['keterangan']
        jumlah = float(request.form['jumlah'])
        bulan = tanggal.split('-')[1] if '-' in tanggal and len(tanggal.split('-')) >= 2 else '01'
        
        with get_db() as conn:
            cursor = conn.cursor()
            cursor.execute("INSERT INTO passive_income (tanggal, kategori, keterangan, jumlah, bulan) VALUES (?, ?, ?, ?, ?)",
                           (tanggal, kategori, keterangan, jumlah, bulan))
        
        flash("Data passive income berhasil disimpan!", "success")
        
    messages = get_flashed_messages(with_categories=True)
    pesan_html = ""
    for cat, msg in messages:
        pesan_html += f"<p style='color: #ccffcc; text-align: center; font-weight: bold; text-shadow: 1px 1px 2px #000;'>{msg}</p>"

    return f"""
    <!DOCTYPE html>
    <html>
    <head><title>Tambah Income - KHAERUL ANWARRUDIN</title>
    <style>
        body {{ min-height: 100vh; display: flex; margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; color: #f5f5f5; {get_dynamic_bg()} }}
        .card {{ {GLASS_CARD_STYLE} width: 100%; max-width: 450px; margin: 0 auto; border-top: 5px solid #d4af37; }}
        label {{ display: block; margin-top: 12px; font-weight: bold; text-shadow: 1px 1px 2px #000; }}
        input, select {{ width: 100%; padding: 10px; margin-top: 5px; border-radius: 4px; border: 1px solid rgba(255,255,255,0.4); box-sizing: border-box; background: rgba(255,255,255,0.85); color: #000; }}
        button {{ width: 100%; margin-top: 20px; padding: 10px; background-color: #2e8b57; color: white; font-weight: bold; border: none; border-radius: 4px; cursor: pointer; }}
    </style>
    </head>
    <body>
        {get_sidebar('income')}
        <div class="card">
            <h2 style="margin-top:0; text-align:center; text-shadow: 1px 1px 2px #000;">{t('tambah_income')}</h2>
            {pesan_html}
            <form method="POST">
                <label>{t('tanggal')}:</label><input type="date" name="tanggal" required>
                <label>{t('kategori')}:</label>
                <select name="kategori">
                    <option value="Sisa Gaji">Sisa Gaji</option>
                    <option value="Sisa Insentif">Sisa Insentif</option>
                    <option value="Parkir">Parkir</option>
                    <option value="Lainnya">Lainnya</option>
                </select>
                <label>{t('keterangan')}:</label><input type="text" name="keterangan" placeholder="...">
                <label>{t('jumlah')} (Rp):</label><input type="number" name="jumlah" required placeholder="500000">
                <button type="submit">{t('simpan_income')}</button>
            </form>
        </div>
        </div>
    </div>
    </body>
    </html>
    """

@app.route('/hapus/<tipe>/<int:id>', methods=['POST'])
def hapus_data(tipe, id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    with get_db() as conn:
        cursor = conn.cursor()
        if tipe == 'income':
            cursor.execute("DELETE FROM passive_income WHERE id=?", (id,))
        elif tipe == 'pengeluaran':
            cursor.execute("DELETE FROM pengeluaran WHERE id=?", (id,))
    
    flash("Data berhasil dihapus!", "success")
    return redirect(url_for('laporan'))

@app.route('/edit/<tipe>/<int:id>', methods=['POST'])
def edit_data(tipe, id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    tanggal = request.form['tanggal']
    kategori = request.form['kategori']
    keterangan = request.form['keterangan']
    jumlah = float(request.form['jumlah'])
    bulan = tanggal.split('-')[1] if '-' in tanggal and len(tanggal.split('-')) >= 2 else '01'
    
    with get_db() as conn:
        cursor = conn.cursor()
        if tipe == 'income':
            cursor.execute("UPDATE passive_income SET tanggal=?, kategori=?, keterangan=?, jumlah=?, bulan=? WHERE id=?",
                           (tanggal, kategori, keterangan, jumlah, bulan, id))
        elif tipe == 'pengeluaran':
            cursor.execute("UPDATE pengeluaran SET tanggal=?, kategori=?, keterangan=?, jumlah=?, bulan=? WHERE id=?",
                           (tanggal, kategori, keterangan, jumlah, bulan, id))
            
    flash("Data berhasil diperbarui!", "success")
    return redirect(url_for('laporan'))

@app.route('/export-excel')
def export_excel():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    selected_month = request.args.get('bulan')
    
    with get_db() as conn:
        if selected_month:
            query_income = f"SELECT id, tanggal, kategori, keterangan, jumlah, bulan FROM passive_income WHERE bulan = '{selected_month}' OR SUBSTR(tanggal, 1, 7) = '{selected_month}'"
            query_pengeluaran = f"SELECT id, tanggal, kategori, keterangan, jumlah, bulan FROM pengeluaran WHERE bulan = '{selected_month}' OR SUBSTR(tanggal, 1, 7) = '{selected_month}'"
            filename_suffix = f"_{selected_month}"
        else:
            query_income = "SELECT id, tanggal, kategori, keterangan, jumlah, bulan FROM passive_income"
            query_pengeluaran = "SELECT id, tanggal, kategori, keterangan, jumlah, bulan FROM pengeluaran"
            filename_suffix = "_Semua"

        df_income = pd.read_sql_query(query_income, conn)
        df_pengeluaran = pd.read_sql_query(query_pengeluaran, conn)
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_income.to_excel(writer, sheet_name='Passive Income', index=False)
        df_pengeluaran.to_excel(writer, sheet_name='Pengeluaran', index=False)
        
        # Definisikan garis border tipis
        thin_border = Border(
            left=Side(style='thin', color='000000'),
            right=Side(style='thin', color='000000'),
            top=Side(style='thin', color='000000'),
            bottom=Side(style='thin', color='000000')
        )
        
        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            for col in worksheet.columns:
                max_len = 0
                col_letter = col[0].column_letter
                col_header = str(col[0].value).lower()
                
                for cell in col:
                    if cell.value is not None:
                        max_len = max(max_len, len(str(cell.value)))
                    if col_header in ['jumlah', 'nominal', 'total', 'harga']:
                        if cell.row > 1 and isinstance(cell.value, (int, float)):
                            cell.number_format = 'Rp #,##0'
                
                worksheet.column_dimensions[col_letter].width = max(max_len + 4, 12)
            
            # Terapkan border ke setiap sel di worksheet setelah data dimasukkan
            for row in worksheet.iter_rows(min_row=1, max_row=worksheet.max_row, min_col=1, max_col=worksheet.max_column):
                for cell in row:
                    cell.border = thin_border

    output.seek(0)
    
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'Laporan_Keuangan{filename_suffix}.xlsx'
    )

@app.route('/laporan')
def laporan():
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    daftar_bulan = [
        ('01', 'Januari'), ('02', 'Februari'), ('03', 'Maret'), ('04', 'April'), 
        ('05', 'Mei'), ('06', 'Juni'), ('07', 'Juli'), ('08', 'Agustus'), 
        ('09', 'September'), ('10', 'Oktober'), ('11', 'November'), ('12', 'Desember')
    ]
    bulan_pilih_list = request.args.getlist('bulan')
    
    with get_db() as conn:
        cursor = conn.cursor()
        if bulan_pilih_list:
            placeholders = ','.join(['?'] * len(bulan_pilih_list))
            cursor.execute(f"SELECT * FROM pengeluaran WHERE bulan IN ({placeholders}) OR SUBSTR(tanggal, 6, 2) IN ({placeholders}) ORDER BY tanggal DESC", bulan_pilih_list + bulan_pilih_list)
            data_pengeluaran_raw = cursor.fetchall()
            
            cursor.execute(f"SELECT * FROM passive_income WHERE bulan IN ({placeholders}) OR SUBSTR(tanggal, 6, 2) IN ({placeholders}) ORDER BY tanggal DESC", bulan_pilih_list + bulan_pilih_list)
            data_income_raw = cursor.fetchall()
            
            cursor.execute(f"SELECT SUM(jumlah) AS sum_val FROM pengeluaran WHERE bulan IN ({placeholders}) OR SUBSTR(tanggal, 6, 2) IN ({placeholders})", bulan_pilih_list + bulan_pilih_list)
            r_p = cursor.fetchone()
            total_pengeluaran = r_p['sum_val'] if r_p and r_p['sum_val'] else 0
            
            cursor.execute(f"SELECT SUM(jumlah) AS sum_val FROM passive_income WHERE bulan IN ({placeholders}) OR SUBSTR(tanggal, 6, 2) IN ({placeholders})", bulan_pilih_list + bulan_pilih_list)
            r_i = cursor.fetchone()
            total_income = r_i['sum_val'] if r_i and r_i['sum_val'] else 0

            cursor.execute(f"SELECT kategori, SUM(jumlah) AS sum_val FROM pengeluaran WHERE bulan IN ({placeholders}) OR SUBSTR(tanggal, 6, 2) IN ({placeholders}) GROUP BY kategori", bulan_pilih_list + bulan_pilih_list)
            kat_pengeluaran_raw = cursor.fetchall()

            cursor.execute(f"SELECT kategori, SUM(jumlah) AS sum_val FROM passive_income WHERE bulan IN ({placeholders}) OR SUBSTR(tanggal, 6, 2) IN ({placeholders}) GROUP BY kategori", bulan_pilih_list + bulan_pilih_list)
            kat_income_raw = cursor.fetchall()
        else:
            cursor.execute("SELECT * FROM pengeluaran ORDER BY tanggal DESC")
            data_pengeluaran_raw = cursor.fetchall()
            
            cursor.execute("SELECT * FROM passive_income ORDER BY tanggal DESC")
            data_income_raw = cursor.fetchall()
            
            cursor.execute("SELECT SUM(jumlah) AS sum_val FROM pengeluaran")
            r_p = cursor.fetchone()
            total_pengeluaran = r_p['sum_val'] if r_p and r_p['sum_val'] else 0
            
            cursor.execute("SELECT SUM(jumlah) AS sum_val FROM passive_income")
            r_i = cursor.fetchone()
            total_income = r_i['sum_val'] if r_i and r_i['sum_val'] else 0

            cursor.execute("SELECT kategori, SUM(jumlah) AS sum_val FROM pengeluaran GROUP BY kategori")
            kat_pengeluaran_raw = cursor.fetchall()

            cursor.execute("SELECT kategori, SUM(jumlah) AS sum_val FROM passive_income GROUP BY kategori")
            kat_income_raw = cursor.fetchall()

    total_gabungan = total_income + total_pengeluaran
    persen_income = (total_income / total_gabungan * 100) if total_gabungan > 0 else 0.0
    persen_pengeluaran = (total_pengeluaran / total_gabungan * 100) if total_gabungan > 0 else 0.0
        
    selisih = total_income - total_pengeluaran
    persen_selisih = (abs(selisih) / total_gabungan * 100) if total_gabungan > 0 else 0.0

    html_pengeluaran = ""
    for index, row in enumerate(data_pengeluaran_raw):
        extra_class = " row-lebih-10-pengeluaran" if index >= 10 else ""
        style_display = "display: none;" if index >= 10 else ""
        jumlah_formatted = f"Rp {row['jumlah']:,}".replace(',', '.')
        
        html_pengeluaran += f"""
        <tr class="row-data-pengeluaran{extra_class}" style="{style_display}">
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2);">{row['tanggal']}</td>
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2);"><span style="background: rgba(212,175,55,0.4); padding: 4px 8px; border-radius: 4px; font-size: 12px;">{row['kategori']}</span></td>
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2);">{row['keterangan']}</td>
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2); font-weight: bold; color: #ffcccc;">{jumlah_formatted}</td>
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2); text-align: center;">
                <button onclick="bukaModalEdit('pengeluaran', '{row['id']}', '{row['tanggal']}', '{row['kategori']}', '{row['keterangan']}', '{row['jumlah']}')" style="background: rgba(30,144,255,0.3); border: 1px solid #1e90ff; color: #add8e6; padding: 4px 8px; border-radius: 4px; cursor: pointer; font-size: 11px; font-weight: bold; margin-right: 4px;">{t('edit')}</button>
                <form action="/hapus/pengeluaran/{row['id']}" method="POST" style="display:inline;" onsubmit="return confirm('Yakin ingin menghapus data ini?');">
                    <button type="submit" style="background: rgba(220,20,60,0.3); border: 1px solid #dc143c; color: #ff9999; padding: 4px 8px; border-radius: 4px; cursor: pointer; font-size: 11px; font-weight: bold;">{t('hapus')}</button>
                </form>
            </td>
        </tr>
        """

    html_income = ""
    for index, row in enumerate(data_income_raw):
        extra_class = " row-lebih-10-income" if index >= 10 else ""
        style_display = "display: none;" if index >= 10 else ""
        jumlah_formatted = f"Rp {row['jumlah']:,}".replace(',', '.')
        
        html_income += f"""
        <tr class="row-data-income{extra_class}" style="{style_display}">
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2);">{row['tanggal']}</td>
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2);"><span style="background: rgba(212,175,55,0.4); padding: 4px 8px; border-radius: 4px; font-size: 12px;">{row['kategori']}</span></td>
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2);">{row['keterangan']}</td>
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2); font-weight: bold; color: #ccffcc;">{jumlah_formatted}</td>
            <td style="padding: 12px; border-bottom: 1px solid rgba(255,255,255,0.2); text-align: center;">
                <button onclick="bukaModalEdit('income', '{row['id']}', '{row['tanggal']}', '{row['kategori']}', '{row['keterangan']}', '{row['jumlah']}')" style="background: rgba(30,144,255,0.3); border: 1px solid #1e90ff; color: #add8e6; padding: 4px 8px; border-radius: 4px; cursor: pointer; font-size: 11px; font-weight: bold; margin-right: 4px;">{t('edit')}</button>
                <form action="/hapus/income/{row['id']}" method="POST" style="display:inline;" onsubmit="return confirm('Yakin ingin menghapus data ini?');">
                    <button type="submit" style="background: rgba(220,20,60,0.3); border: 1px solid #dc143c; color: #ff9999; padding: 4px 8px; border-radius: 4px; cursor: pointer; font-size: 11px; font-weight: bold;">{t('hapus')}</button>
                </form>
            </td>
        </tr>
        """

    total_pengeluaran_str = f"Rp {total_pengeluaran:,}".replace(',', '.')
    total_income_str = f"Rp {total_income:,}".replace(',', '.')
    selisih_str = f"Rp {abs(selisih):,}".replace(',', '.')
    selisih_label = f"<span style='color: #ccffcc;'>+{selisih_str}</span>" if selisih >= 0 else f"<span style='color: #ffcccc;'>-{selisih_str}</span>"

    info_filter_aktif = f" ({len(bulan_pilih_list)} Bulan Dipilih)" if bulan_pilih_list else ""
    options_bulan = "".join([f"<label style='display: block; font-weight: normal; font-size: 14px; margin-bottom: 8px; cursor: pointer;'><input type='checkbox' name='bulan' value='{b[0]}' {'checked' if b[0] in bulan_pilih_list else ''} style='margin-right: 8px;'> {b[1]} ({b[0]})</label>" for b in daftar_bulan])

    query_string_excel = "&".join([f"bulan={b}" for b in bulan_pilih_list]) if bulan_pilih_list else ""
    url_export_excel = f"/export-excel?{query_string_excel}" if query_string_excel else "/export-excel"

    messages = get_flashed_messages(with_categories=True)
    pesan_html = ""
    for cat, msg in messages:
        pesan_html += f"<p style='color: #ccffcc; text-align: center; font-weight: bold;'>{msg}</p>"

    script_js = f"""
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.0.0"></script>
    <script>
        Chart.register(ChartDataLabels);

        let showAllIncome = false;
        function toggleIncome() {{
            const rows = document.querySelectorAll('.row-lebih-10-income');
            showAllIncome = !showAllIncome;
            rows.forEach(row => {{
                row.style.display = showAllIncome ? '' : 'none';
            }});
        }}

        let showAllPengeluaran = false;
        function togglePengeluaran() {{
            const rows = document.querySelectorAll('.row-lebih-10-pengeluaran');
            showAllPengeluaran = !showAllPengeluaran;
            rows.forEach(row => {{
                row.style.display = showAllPengeluaran ? '' : 'none';
            }});
        }}

        function bukaModalEdit(tipe, id, tanggal, kategori, keterangan, jumlah) {{
            const modal = document.getElementById('modalEdit');
            const form = document.getElementById('formEdit');
            form.action = '/edit/' + tipe + '/' + id;
            
            document.getElementById('editTanggal').value = tanggal;
            document.getElementById('editKeterangan').value = keterangan;
            document.getElementById('editJumlah').value = jumlah;
            
            const selectKat = document.getElementById('editKategori');
            selectKat.innerHTML = '';
            
            let options = (tipe === 'income') 
                ? ['Sisa Gaji', 'Sisa Insentif', 'Parkir', 'Lainnya']
                : ['Makanan', 'Transportasi', 'Belanja', 'Tagihan', 'Lainnya'];
            
            options.forEach(opt => {{
                let el = document.createElement('option');
                el.value = opt;
                el.text = opt;
                if (opt === kategori) el.selected = true;
                selectKat.appendChild(el);
            }});
            
            modal.style.display = 'flex';
        }}

        function tutupModalEdit() {{
            document.getElementById('modalEdit').style.display = 'none';
        }}

        const utamaLabels = ['Passive Income', 'Expenses', 'Net Difference'];
        const utamaData = [{total_income}, {total_pengeluaran}, {abs(selisih)}];

        const ctxPie = document.getElementById('laporanPieChart').getContext('2d');
        let laporanPieChart = new Chart(ctxPie, {{
            type: 'pie',
            data: {{
                labels: utamaLabels,
                datasets: [{{
                    data: utamaData,
                    backgroundColor: [
                        'rgba(46, 139, 87, 0.7)',
                        'rgba(220, 20, 60, 0.7)',
                        'rgba(255, 215, 0, 0.7)'
                    ],
                    borderColor: [
                        'rgba(46, 139, 87, 1)',
                        'rgba(220, 20, 60, 1)',
                        'rgba(255, 215, 0, 1)'
                    ],
                    borderWidth: 1
                }}]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                plugins: {{
                    legend: {{ labels: {{ color: 'white' }} }},
                    datalabels: {{
                        color: '#ffffff',
                        font: {{ weight: 'bold', size: 13 }},
                        formatter: (value, ctx) => {{
                            let sum = ctx.chart.data.datasets[0].data.reduce((a, b) => a + b, 0);
                            if (sum === 0) return '0%';
                            return (value * 100 / sum).toFixed(1) + '%';
                        }}
                    }}
                }}
            }}
        }});
    </script>
    """

    return f"""
    <!DOCTYPE html>
    <html>
    <head><title>Laporan - KHAERUL ANWARRUDIN</title>
    <style>
        body {{ min-height: 100vh; display: flex; margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; color: #f5f5f5; {get_dynamic_bg()} }}
        .container {{ width: 100%; max-width: 1000px; margin: 0 auto; }}
        .card {{ {GLASS_CARD_STYLE} margin-bottom: 25px; border-top: 5px solid #d4af37; }}
        table {{ width: 100%; border-collapse: collapse; margin-top: 15px; font-size: 14px; }}
        th {{ background: rgba(0, 0, 0, 0.4); padding: 12px; text-align: left; border-bottom: 2px solid #d4af37; color: #d4af37; }}
        .summary-box {{ display: flex; justify-content: space-around; text-align: center; margin-top: 15px; gap: 15px; flex-wrap: wrap; }}
        .summary-item {{ background: rgba(0,0,0,0.3); padding: 15px; border-radius: 8px; flex: 1; min-width: 200px; border-left: 4px solid #d4af37; }}
        
        .modal-overlay {{ display: none; position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.7); backdrop-filter: blur(5px); z-index: 2000; justify-content: center; align-items: center; }}
        .modal-card {{ background: #1e1e2f; border: 1px solid rgba(255,255,255,0.2); padding: 25px; border-radius: 12px; width: 100%; max-width: 400px; box-shadow: 0 8px 32px rgba(0,0,0,0.5); color: #fff; border-top: 5px solid #d4af37; }}
        .modal-card input, .modal-card select {{ width: 100%; padding: 10px; margin-top: 5px; margin-bottom: 12px; border-radius: 4px; border: 1px solid rgba(255,255,255,0.4); background: rgba(255,255,255,0.85); color: #000; box-sizing: border-box; }}
        .modal-card label {{ display: block; font-weight: bold; font-size: 13px; text-shadow: 1px 1px 2px #000; }}
    </style>
    </head>
    <body>
        {get_sidebar('laporan')}
        <div class="container">
            {pesan_html}
            <div class="card">
                <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 15px; margin-bottom: 15px;">
                    <h2 style="margin:0; text-shadow: 1px 1px 2px #000;">{t('filter_laporan')}</h2>
                    <a href="{url_export_excel}" style="background: rgba(46, 139, 87, 0.8); border: 1px solid #3cb371; color: white; padding: 8px 16px; border-radius: 6px; text-decoration: none; font-weight: bold; font-size: 14px; display: inline-flex; align-items: center; gap: 6px;">📥 {t('export_excel')}</a>
                </div>
                <form method="GET">
                    <details style="margin-bottom: 15px; background: rgba(0,0,0,0.25); border: 1px solid rgba(255,255,255,0.2); border-radius: 6px; padding: 10px 15px;">
                        <summary style="cursor: pointer; font-weight: bold; color: #d4af37; outline: none;">{t('pilih_bulan')}{info_filter_aktif}</summary>
                        <div style="margin-top: 12px; padding-top: 10px; border-top: 1px solid rgba(255,255,255,0.1); display: grid; grid-template-columns: repeat(auto-fill, minmax(140px, 1fr)); gap: 8px;">
                            {options_bulan}
                        </div>
                    </details>
                    <button type="submit" style="padding: 8px 20px; background: #2e8b57; border: none; color: white; font-weight: bold; border-radius: 4px; cursor: pointer;">{t('terapkan_filter')}</button>
                    <a href="/laporan" style="margin-left: 10px; color: #ffcccc; text-decoration: none; font-weight: bold;">{t('reset_filter')}</a>
                </form>
            </div>

            <div class="card">
                <h2 style="margin-top:0; text-shadow: 1px 1px 2px #000;">{t('ringkasan_keuangan')}</h2>
                <div class="summary-box">
                    <div class="summary-item">
                        <p style="margin:0; font-size:13px; color:#ddd;">{t('total_income')}</p>
                        <h3 style="margin:5px 0; color:#ccffcc;">{total_income_str}</h3>
                        <span style="background: rgba(46, 139, 87, 0.3); color: #ccffcc; padding: 2px 8px; border-radius: 4px; font-size: 12px; font-weight: bold;">{persen_income:.1f}%</span>
                    </div>
                    <div class="summary-item">
                        <p style="margin:0; font-size:13px; color:#ddd;">{t('total_keluar')}</p>
                        <h3 style="margin:5px 0; color:#ffcccc;">{total_pengeluaran_str}</h3>
                        <span style="background: rgba(220, 20, 60, 0.3); color: #ffcccc; padding: 2px 8px; border-radius: 4px; font-size: 12px; font-weight: bold;">{persen_pengeluaran:.1f}%</span>
                    </div>
                    <div class="summary-item">
                        <p style="margin:0; font-size:13px; color:#ddd;">{t('selisih_bersih')}</p>
                        <h3 style="margin:5px 0; font-size: 15px;">{selisih_label}</h3>
                        <span style="background: rgba(255, 215, 0, 0.3); color: #ffeb3b; padding: 2px 8px; border-radius: 4px; font-size: 12px; font-weight: bold;">{persen_selisih:.1f}%</span>
                    </div>
                </div>
            </div>

            <div class="card">
                <h2 style="margin-top:0; color: #d4af37; text-align: center;">{t('grafik_pie')}</h2>
                <div style="position: relative; height: 280px; width: 100%;">
                    <canvas id="laporanPieChart"></canvas>
                </div>
            </div>

            <div class="card">
                <h2 style="margin-top:0; text-shadow: 1px 1px 2px #000;">{t('riwayat_income')}</h2>
                <table>
                    <tr><th>{t('tanggal')}</th><th>{t('kategori')}</th><th>{t('keterangan')}</th><th>{t('jumlah')}</th><th style="text-align: center;">{t('aksi')}</th></tr>
                    {html_income}
                </table>
                { f'<div style="text-align: center; margin-top: 15px;"><button id="btn-income" onclick="toggleIncome()" style="background: rgba(212,175,55,0.2); border: 1px solid #d4af37; color: #d4af37; padding: 8px 20px; border-radius: 4px; cursor: pointer; font-weight: bold;">{t("tampilkan_semua_income")}</button></div>' if len(data_income_raw) > 10 else '' }
            </div>

            <div class="card">
                <h2 style="margin-top:0; text-shadow: 1px 1px 2px #000;">{t('riwayat_pengeluaran')}</h2>
                <table>
                    <tr><th>{t('tanggal')}</th><th>{t('kategori')}</th><th>{t('keterangan')}</th><th>{t('jumlah')}</th><th style="text-align: center;">{t('aksi')}</th></tr>
                    {html_pengeluaran}
                </table>
                { f'<div style="text-align: center; margin-top: 15px;"><button id="btn-pengeluaran" onclick="togglePengeluaran()" style="background: rgba(212,175,55,0.2); border: 1px solid #d4af37; color: #d4af37; padding: 8px 20px; border-radius: 4px; cursor: pointer; font-weight: bold;">{t("tampilkan_semua_keluar")}</button></div>' if len(data_pengeluaran_raw) > 10 else '' }
            </div>
        </div>
        </div>
    </div>

        <!-- MODAL EDIT -->
        <div id="modalEdit" class="modal-overlay">
            <div class="modal-card">
                <h3 style="margin-top: 0; color: #d4af37; text-align: center;">Edit Data</h3>
                <form id="formEdit" method="POST">
                    <label>{t('tanggal')}:</label>
                    <input type="date" id="editTanggal" name="tanggal" required>
                    <label>{t('kategori')}:</label>
                    <select id="editKategori" name="kategori"></select>
                    <label>{t('keterangan')}:</label>
                    <input type="text" id="editKeterangan" name="keterangan" required>
                    <label>{t('jumlah')} (Rp):</label>
                    <input type="number" id="editJumlah" name="jumlah" required>
                    <div style="display: flex; gap: 10px; margin-top: 15px;">
                        <button type="submit" style="flex: 1; padding: 10px; background: #2e8b57; border: none; color: white; font-weight: bold; border-radius: 4px; cursor: pointer;">{t('simpan')}</button>
                        <button type="button" onclick="tutupModalEdit()" style="flex: 1; padding: 10px; background: #555; border: none; color: white; font-weight: bold; border-radius: 4px; cursor: pointer;">{t('batal')}</button>
                    </div>
                </form>
            </div>
        </div>
    {script_js}
    </body>
    </html>
    """

@app.route('/pengaturan', methods=['GET', 'POST'])
def pengaturan():
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    user = get_user_profil()
    
    if request.method == 'POST':
        nama_lengkap = request.form['nama_lengkap']
        email = request.form['email']
        no_hp = request.form['no_hp']
        biodata = request.form['biodata']
        bahasa = request.form['bahasa']
        aktifkan_2fa = 'two_fa' in request.form
        secret_2fa = request.form.get('secret_2fa', user['secret_2fa'])
        kode_otp = request.form.get('kode_otp', '')
        bg_mode = request.form.get('bg_mode', 'default')
        
        if aktifkan_2fa and user['two_fa'] == 0:
            if not kode_otp.strip():
                flash('Gagal: Masukkan 6 digit kode OTP untuk mengaktifkan 2FA!', 'danger')
                return redirect(url_for('pengaturan'))
            totp = pyotp.TOTP(secret_2fa)
            if not totp.verify(kode_otp):
                flash('Gagal: Kode verifikasi 2FA salah!', 'danger')
                return redirect(url_for('pengaturan'))
        
        two_fa_val = 1 if aktifkan_2fa else 0
        
        pass_lama = request.form.get('password_lama', '')
        pass_baru = request.form.get('password_baru', '')
        pass_konfirm = request.form.get('password_konfirm', '')
        
        db_pass = user['password']
        
        if pass_baru.strip():
            if not check_password_hash(db_pass, pass_lama):
                flash('Gagal: Password lama salah!', 'danger')
                return redirect(url_for('pengaturan'))
            if pass_baru != pass_konfirm:
                flash('Gagal: Verifikasi password baru tidak cocok!', 'danger')
                return redirect(url_for('pengaturan'))
            password_final = generate_password_hash(pass_baru)
        else:
            password_final = db_pass

        foto_profil = user['foto_profil']
        file_foto = request.files.get('foto_profil')
        if file_foto and file_foto.filename and allowed_file(file_foto.filename):
            filename = secure_filename(file_foto.filename)
            file_foto.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
            foto_profil = filename

        background_val = user['background'] if 'background' in user.keys() else ''
        if bg_mode == 'default':
            background_val = ''
        else:
            file_bg = request.files.get('background_file')
            if file_bg and file_bg.filename and allowed_file(file_bg.filename):
                bg_filename = secure_filename("bg_" + file_bg.filename)
                file_bg.save(os.path.join(app.config['UPLOAD_FOLDER'], bg_filename))
                background_val = bg_filename

        with get_db() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                UPDATE profil SET nama_lengkap=?, email=?, no_hp=?, biodata=?, password=?, foto_profil=?, bahasa=?, two_fa=?, secret_2fa=?, background=? WHERE id=1
            """, (nama_lengkap, email, no_hp, biodata, password_final, foto_profil, bahasa, two_fa_val, secret_2fa, background_val))

        session['nama_lengkap'] = nama_lengkap
        session['foto_profil'] = foto_profil

        flash('Pengaturan & Background berhasil diperbarui!', 'success')
        return redirect(url_for('pengaturan'))

    bahasa_list = ['Indonesia', 'Inggris', 'Spanyol', 'Arab', 'Rusia']
    pilihan_bahasa_html = "".join([f"<option value='{b}' {'selected' if user['bahasa'] == b else ''}>{b}</option>" for b in bahasa_list])
    checked_2fa = "checked" if user['two_fa'] == 1 else ""
    
    secret_key = user['secret_2fa'] if user['secret_2fa'] else pyotp.random_base32()
    issuer_name = "KeuanganApp"
    user_email = user['email']
    uri = pyotp.totp.TOTP(secret_key).provisioning_uri(name=user_email, issuer_name=issuer_name)
    
    img = qrcode.make(uri)
    buffered = io.BytesIO()
    img.save(buffered, format="PNG")
    qr_code_base64 = base64.b64encode(buffered.getvalue()).decode("utf-8")

    current_bg = user['background'] if 'background' in user.keys() else ''
    bg_preview_html = ""
    if current_bg:
        bg_url = current_bg if current_bg.startswith('http') else url_for('static', filename='uploads/' + current_bg)
        bg_preview_html = f"""
        <div style="margin-top: 10px;">
            <p style="font-size: 12px; color: #ccc; margin-bottom: 5px;">Pratinjau Background Saat Ini:</p>
            <img src="{bg_url}" style="width: 100px; height: 60px; object-fit: cover; border-radius: 4px; border: 1px solid #d4af37;">
        </div>
        """

    checked_mode_default = "checked" if not current_bg else ""
    checked_mode_upload = "checked" if current_bg else ""

    messages = get_flashed_messages(with_categories=True)
    pesan_html = ""
    for cat, msg in messages:
        color = "#ccffcc" if cat == "success" else "#ffcccc"
        pesan_html += f"<p style='color: {color}; text-align: center; font-weight:bold; text-shadow: 1px 1px 2px #000;'>{msg}</p>"

    return f"""
    <!DOCTYPE html>
    <html>
    <head><title>Pengaturan - KHAERUL ANWARRUDIN</title>
    <style>
        body {{ min-height: 100vh; display: flex; margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; color: #f5f5f5; {get_dynamic_bg()} }}
        .card {{ {GLASS_CARD_STYLE} width: 100%; max-width: 550px; margin: 0 auto; border-top: 5px solid #d4af37; }}
        label {{ display: block; margin-top: 14px; font-weight: bold; text-shadow: 1px 1px 2px #000; font-size: 14px; }}
        input[type="text"], input[type="email"], input[type="password"], textarea, select {{ width: 100%; padding: 10px; margin-top: 5px; border-radius: 4px; border: 1px solid rgba(255,255,255,0.4); box-sizing: border-box; background: rgba(255,255,255,0.85); color: #000; }}
        button {{ width: 100%; margin-top: 25px; padding: 12px; background-color: #2e8b57; color: white; font-weight: bold; border: none; border-radius: 4px; cursor: pointer; transition: 0.2s; }}
        button:hover {{ background-color: #3cb371; }}
        .section-title {{ color: #d4af37; border-bottom: 1px solid rgba(255,255,255,0.2); padding-bottom: 5px; margin-top: 25px; font-size: 16px; font-weight: bold; }}
    </style>
    </head>
    <body>
        {get_sidebar('pengaturan')}
        <div class="card">
            <h2 style="margin-top:0; text-align:center; text-shadow: 1px 1px 2px #000;">{t('menu_pengaturan')}</h2>
            {pesan_html}
            <form method="POST" enctype="multipart/form-data">
                
                <div class="section-title">👤 {t('profil_tampilan')}</div>
                <label>{t('nama_lengkap')}:</label><input type="text" name="nama_lengkap" value="{user['nama_lengkap']}" required>
                <label>{t('email')}:</label><input type="email" name="email" value="{user['email']}" required>
                <label>{t('no_hp')}:</label><input type="text" name="no_hp" value="{user['no_hp']}">
                <label>{t('biodata')}:</label><textarea name="biodata">{user['biodata']}</textarea>
                <label>{t('ubah_foto')}:</label>
                <input type="file" name="foto_profil" accept="image/*" style="background: white; padding: 6px; margin-top: 5px; color: #000;">

                <div class="section-title">🔒 {t('ganti_password')}</div>
                <label>{t('pass_lama')}:</label><input type="password" name="password_lama" placeholder="...">
                <label>{t('pass_baru')}:</label><input type="password" name="password_baru" placeholder="...">
                <label>{t('pass_konfirm')}:</label><input type="password" name="password_konfirm" placeholder="...">

                <div class="section-title">🌐 {t('pengaturan_bahasa')}</div>
                <label>{t('pilih_bahasa')}:</label>
                <select name="bahasa">
                    {pilihan_bahasa_html}
                </select>

                <div class="section-title">🛡️ {t('verifikasi_2fa')}</div>
                <div style="margin-top: 8px; background: rgba(0,0,0,0.3); padding: 15px; border-radius: 6px; border: 1px solid rgba(255,255,255,0.1);">
                    
                    <div style="text-align: center; margin-bottom: 15px;">
                        <img src="data:image/png;base64,{qr_code_base64}" alt="QR Code Google Authenticator" style="width: 140px; height: 140px; border-radius: 6px; background: white; padding: 5px;">
                    </div>

                    <input type="hidden" name="secret_2fa" value="{secret_key}">
                    <p style="font-size: 12px; color: #ccc; margin: 0 0 10px 0; text-align: center;">Secret Key: <b style="color: #d4af37;">{secret_key}</b></p>

                    <label style="display: flex; align-items: center; gap: 10px; cursor: pointer; margin-top: 0;">
                        <input type="checkbox" name="two_fa" value="1" {checked_2fa} style="width: 18px; height: 18px;"> {t('aktifkan_2fa')}
                    </label>

                    <div style="margin-top: 12px;">
                        <label style="font-size: 13px;">Masukkan 6 Digit Kode OTP dari Google Authenticator:</label>
                        <input type="text" name="kode_otp" placeholder="Contoh: 482910" maxlength="6" style="margin-top: 5px;">
                        <small style="color: #aaa; font-size: 11px; display: block; margin-top: 4px;">Scan QR Code di atas menggunakan aplikasi Google Authenticator, lalu masukkan kodenya untuk verifikasi aktivasi.</small>
                    </div>
                </div>

                <div class="section-title">🎨 {t('ganti_bg')}</div>
                <div style="margin-top: 10px; display: flex; gap: 20px; align-items: center;">
                    <label style="display: flex; align-items: center; gap: 6px; cursor: pointer; margin-top: 0;">
                        <input type="radio" name="bg_mode" value="upload" {checked_mode_upload} onclick="toggleBgInput(true)"> Pilih File Baru
                    </label>
                    <label style="display: flex; align-items: center; gap: 6px; cursor: pointer; margin-top: 0;">
                        <input type="radio" name="bg_mode" value="default" {checked_mode_default} onclick="toggleBgInput(false)"> Gunakan Default
                    </label>
                </div>

                <div id="uploadContainer" style="margin-top: 10px; {'display: none;' if not current_bg else ''}">
                    <label>{t('upload_bg')}:</label>
                    <input type="file" name="background_file" accept="image/*" style="background: white; padding: 6px; margin-top: 5px; color: #000;">
                </div>
                {bg_preview_html}

                <button type="submit">{t('simpan_semua')}</button>
            </form>
        </div>
        </div>
    </div>
    <script>
        function toggleBgInput(isUpload) {{
            const container = document.getElementById('uploadContainer');
            container.style.display = isUpload ? 'block' : 'none';
        }}
    </script>
    </body>
    </html>
    """

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

if __name__ == '__main__':
    app.run(debug=True)