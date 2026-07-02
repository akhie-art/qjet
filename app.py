# -*- coding: utf-8 -*-
import time
import os
import threading
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from selenium.common.exceptions import TimeoutException, WebDriverException
import FreeSimpleGUI as sg

# --- Konfigurasi ---
BASE_URL = "https://lakupandai.bankjateng.co.id"
PROGRESS_FILE = "progress.txt"

# Variabel untuk mengontrol thread
automation_thread = None
stop_event = threading.Event()
pause_event = threading.Event()
pause_event.set() # Start in an unpaused state

# --- Fungsi untuk Manajemen Progres ---
def get_progress():
    """Mengambil indeks progres terakhir dari file."""
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE, 'r') as f:
            try:
                return int(f.read().strip())
            except (IOError, ValueError):
                return 0
    return 0

def save_progress(index):
    """Menyimpan indeks progres saat ini ke file."""
    with open(PROGRESS_FILE, 'w') as f:
        f.write(str(index))
        print(f"✅ Progres disimpan: NOP ke-{index+1}")

def safe_send_keys(wait, by, value, text):
    """Mengisi input teks dengan penanganan stale element dan retry."""
    for i in range(3):
        try:
            element = wait.until(EC.presence_of_element_located((by, value)))
            element.clear()
            element.send_keys(text)
            return element
        except Exception as e:
            if i == 2:  # Percobaan terakhir
                raise e
            time.sleep(1)

def safe_click(wait, by, value):
    """Menekan tombol dengan penanganan stale element dan retry."""
    for i in range(3):
        try:
            element = wait.until(EC.element_to_be_clickable((by, value)))
            element.click()
            return element
        except Exception as e:
            if i == 2:  # Percobaan terakhir
                raise e
            time.sleep(1)

# --- Fungsi Utama untuk Otomatisasi ---
def run_automation(username, password, pin, data_file_path, window):
    window.write_event_value('-UPDATE_STATUS-', '⏳ Memuat data...')
    
    # 1. Muat data dari file Excel
    try:
        workbook = load_workbook(data_file_path)
        sheet = workbook.active
        all_data = [row[0] for row in sheet.iter_rows(min_row=2, values_only=True)]
    except FileNotFoundError:
        window.write_event_value('-ERROR-', f"❌ Error: File '{data_file_path}' tidak ditemukan.")
        return
    except InvalidFileException:
        window.write_event_value('-ERROR-', f"❌ Error: File '{data_file_path}' bukan format Excel yang valid.")
        return

    if not all_data:
        window.write_event_value('-UPDATE_STATUS-', "⚠️ File data.xlsx kosong.")
        return

    total_nop = len(all_data)
    window['-PROGRESS_BAR-'].update(0, max=total_nop)
    window.write_event_value('-UPDATE_STATUS-', f'Total NOP ditemukan: {total_nop}')

    # 2. Inisialisasi WebDriver
    try:
        driver = webdriver.Chrome()
        wait = WebDriverWait(driver, 20)

        # a. Navigasi ke halaman utama untuk login
        driver.get(f"{BASE_URL}/signin")
        window.write_event_value('-UPDATE_STATUS-', "🌍 Mengarahkan ke halaman login...")

        # b. Tunggu elemen login muncul dan isi kredensial
        window.write_event_value('-UPDATE_STATUS-', "⏳ Menunggu formulir login...")
        try:
            safe_send_keys(wait, By.ID, "username", username)
            safe_send_keys(wait, By.ID, "password0", password)
            time.sleep(1)
            safe_click(wait, By.ID, "submit")
        except Exception as e:
            window.write_event_value('-ERROR-', f"❌ Gagal login: {e}")
            driver.quit()
            return

        window.write_event_value('-UPDATE_STATUS-', "✅ Login berhasil. Memulai proses...")
        time.sleep(3)
        
        # 3. Dapatkan progres terakhir
        start_index = get_progress()
        window.write_event_value('-UPDATE_STATUS-', f"Memulai dari NOP progres terakhir: {start_index+1}")
        window['-PROGRESS_BAR-'].update(start_index)

        # 4. Loop melalui NOP
        for i in range(start_index, total_nop):
            # Cek jika tombol stop ditekan
            if stop_event.is_set():
                break
            
            # Cek jika tombol jeda ditekan
            pause_event.wait()
            if stop_event.is_set():
                break

            nop = str(all_data[i]).strip()
            
            if not nop:
                window.write_event_value('-UPDATE_STATUS-', f"⚠️ NOP kosong di baris {i+2}, melewati...")
                save_progress(i + 1)
                window['-PROGRESS_BAR-'].update(i + 1)
                continue
            
            window.write_event_value('-UPDATE_STATUS-', f"--- Memproses NOP: {nop} (ke-{i+1} dari {total_nop}) ---")

            # a. Navigasi ke halaman PBB dan proses transaksi
            try:
                driver.get(f"{BASE_URL}/trx_pbb")
                
                # b. Isi formulir dan kirim NOP & PIN
                safe_send_keys(wait, By.XPATH, '//*[@name="inputDesc" or @name="orderId1"]', nop)
                safe_send_keys(wait, By.XPATH, '//*[@name="pinUser" or @name="inputPIN"]', pin)
                time.sleep(1)
                safe_click(wait, By.XPATH, '//button[@type="submit"] | //input[@type="submit"]')
                
                # d. Tunggu hasil transaksi atau navigasi
                time.sleep(5)
                
                if "TAGIHAN TIDAK TERSEDIA" in driver.page_source:
                    window.write_event_value('-UPDATE_STATUS-', "⚠️ TAGIHAN TIDAK TERSEDIA. Melewati NOP ini.")
                    window.write_event_value('-LOG_RESULT-', f"❌ Tagihan tidak tersedia: NOP {nop}")
                    try:
                        ok_btn = driver.find_element(By.CSS_SELECTOR, ".swal2-confirm")
                        ok_btn.click()
                        time.sleep(1)
                    except Exception:
                        pass
                    save_progress(i + 1)
                    window['-PROGRESS_BAR-'].update(i + 1)
                    continue

                # e. Halaman Konfirmasi (trx_billpayment)
                if "trx_billpayment" in driver.current_url:
                    window.write_event_value('-UPDATE_STATUS-', "Lanjut ke halaman konfirmasi pembayaran.")
                    safe_send_keys(wait, By.XPATH, "//*[@name='feeAgent' or @name='feeAmount']", "0")
                    time.sleep(1)
                    safe_click(wait, By.XPATH, "//button[@type='submit'] | //input[@type='submit'] | //*[@id='proses']")
                    time.sleep(5)

                # f. Halaman Transaksi Sukses/Gagal (trx_billpayment_conf)
                if "trx_billpayment_conf" in driver.current_url:
                    wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
                    if "Transaksi Sukses" in driver.page_source:
                        window.write_event_value('-UPDATE_STATUS-', "✅ Transaksi sukses!")
                        window.write_event_value('-LOG_RESULT-', f"✅ Berhasil: NOP {nop}")
                    else:
                        window.write_event_value('-UPDATE_STATUS-', "❌ Transaksi gagal.")
                        window.write_event_value('-LOG_RESULT-', f"❌ Gagal: NOP {nop}")
                else:
                    window.write_event_value('-UPDATE_STATUS-', "⚠️ Halaman tidak terduga. Melewati NOP ini.")
                    window.write_event_value('-LOG_RESULT-', f"⚠️ Gagal (Halaman Tidak Terduga): NOP {nop}")
                
                save_progress(i + 1)
                window['-PROGRESS_BAR-'].update(i + 1)

            except Exception as e:
                window.write_event_value('-UPDATE_STATUS-', f"❌ Gagal memproses NOP: {e.__class__.__name__}")
                window.write_event_value('-LOG_RESULT-', f"❌ Gagal (Error: {str(e)}): NOP {nop}")
                save_progress(i + 1)
                window['-PROGRESS_BAR-'].update(i + 1)
    
    except Exception as e:
        window.write_event_value('-ERROR-', f"❌ Terjadi kesalahan yang tidak terduga: {e}")
        
    finally:
        window.write_event_value('-UPDATE_STATUS-', "--- Proses Selesai ---")
        window.write_event_value('-FINISH_AUTOMATION-', None)
        try:
            driver.quit()
        except:
            pass

# --- Bagian GUI ---
def create_gui():
    # Mengatur tema modern minimalis
    sg.LOOK_AND_FEEL_TABLE['ModernClean'] = {
        'BACKGROUND': '#f8fafc',  # Slate 50
        'TEXT': '#334155',        # Slate 700
        'INPUT': '#ffffff',
        'TEXT_INPUT': '#0f172a',  # Slate 900
        'SCROLL': '#cbd5e1',
        'BUTTON': ('#ffffff', '#4f46e5'), # Indigo 600
        'PROGRESS': ('#10b981', '#e2e8f0'), # Emerald / Slate 200
        'BORDER': 1,
        'SLIDER_DEPTH': 0,
        'PROGRESS_DEPTH': 0,
    }
    sg.theme('ModernClean')
    sg.set_options(element_padding=(8, 8), font=('Helvetica Neue', 10), border_width=1)

    layout = [
        # Header Aplikasi
        [
            sg.Text('🤖 Autopilot Pembayaran PBB', font=('Helvetica Neue', 16, 'bold'), text_color='#0f172a', pad=((12, 12), (15, 2))),
        ],
        [
            sg.Text('Otomatisasi pengisian data NOP Pajak Bank Jateng', font=('Helvetica Neue', 9), text_color='#64748b', pad=((12, 12), (0, 15)))
        ],
        
        # Section 1: Pengaturan Data & Akun
        [sg.Frame(' Pengaturan Akun & Berkas ', [
            [
                sg.Text('📂 File Excel', size=(12, 1), font=('Helvetica Neue', 9, 'bold'), text_color='#475569'), 
                sg.Input(key='-DATA_FILE-', font=('Helvetica Neue', 10), size=(30, 1)), 
                sg.FileBrowse('Cari Berkas', file_types=(("Excel Files", "*.xlsx"),), button_color=('#ffffff', '#4f46e5'), size=(10, 1))
            ],
            [
                sg.Text('👤 Username', size=(12, 1), font=('Helvetica Neue', 9, 'bold'), text_color='#475569'), 
                sg.Input(key='-USERNAME-', font=('Helvetica Neue', 10), size=(42, 1))
            ],
            [
                sg.Text('🔑 Password', size=(12, 1), font=('Helvetica Neue', 9, 'bold'), text_color='#475569'), 
                sg.Input(key='-PASSWORD-', password_char='*', font=('Helvetica Neue', 10), size=(32, 1)),
                sg.Button('👁️', key='-TOGGLE_PASSWORD-', size=(3, 1), button_color=('#334155', '#e2e8f0'), font=('Helvetica Neue', 10, 'bold'))
            ],
            [
                sg.Text('🔒 PIN Transaksi', size=(12, 1), font=('Helvetica Neue', 9, 'bold'), text_color='#475569'), 
                sg.Input(key='-PIN-', password_char='*', font=('Helvetica Neue', 10), size=(32, 1)),
                sg.Button('👁️', key='-TOGGLE_PIN-', size=(3, 1), button_color=('#334155', '#e2e8f0'), font=('Helvetica Neue', 10, 'bold'))
            ]
        ], font=('Helvetica Neue', 9, 'bold'), title_color='#4f46e5', pad=((12, 12), (0, 12)), border_width=1)],
        
        # Section 2: Kontrol
        [sg.Frame(' Kontrol Jalannya Proses ', [
            [
                sg.Button('▶️ Mulai', key='-START-', button_color=('#ffffff', '#10b981'), size=(12, 1), font=('Helvetica Neue', 10, 'bold')), 
                sg.Button('⏸ Jeda', key='-PAUSE-', button_color=('#ffffff', '#f59e0b'), size=(12, 1), font=('Helvetica Neue', 10, 'bold'), disabled=True), 
                sg.Button('⏹ Berhenti', key='-STOP-', button_color=('#ffffff', '#ef4444'), size=(12, 1), font=('Helvetica Neue', 10, 'bold'), disabled=True)
            ],
            [sg.Button('🔄 Reset Progres Ke Awal (0)', key='-RESET-', button_color=('#ffffff', '#64748b'), size=(39, 1), font=('Helvetica Neue', 9, 'bold'), pad=((6, 6), (5, 5)))]
        ], font=('Helvetica Neue', 9, 'bold'), title_color='#4f46e5', pad=((12, 12), (0, 12)), border_width=1)],
        
        # Section 3: Status & Progress
        [
            sg.Text('Status:', size=(7, 1), font=('Helvetica Neue', 9, 'bold'), text_color='#475569', pad=((12, 0), (5, 5))), 
            sg.Text('Siap', key='-STATUS-', size=(38, 1), font=('Courier New', 10, 'bold'), text_color='#10b981', pad=((0, 12), (5, 5)))
        ],
        [
            sg.ProgressBar(100, orientation='h', size=(39, 14), key='-PROGRESS_BAR-', bar_color=('#10b981', '#cbd5e1'), pad=((12, 12), (0, 12)))
        ],
        
        # Section 4: Log Output
        [
            sg.Text('📋 Log Transaksi', font=('Helvetica Neue', 9, 'bold'), text_color='#475569', pad=((12, 12), (5, 0)))
        ],
        [
            sg.Multiline(size=(52, 7), key='-LOG_OUTPUT-', autoscroll=True, disabled=True, font=('Courier New', 9), background_color='#0f172a', text_color='#38bdf8', pad=((12, 12), (5, 15)))
        ]
    ]

    window = sg.Window('Pengaturan Autopilot PBB', layout, finalize=True)
    
    global automation_thread

    while True:
        event, values = window.read()
        if event == sg.WIN_CLOSED:
            break
        
        if event == '-START-':
            username = values['-USERNAME-']
            password = values['-PASSWORD-']
            pin = values['-PIN-']
            data_file = values['-DATA_FILE-']

            if not username or not password or not pin or not data_file:
                sg.popup_warning('Harap isi semua kolom login, PIN, dan pilih file data.', title='Peringatan')
            else:
                window['-START-'].update(disabled=True)
                window['-PAUSE-'].update(text='⏸ Jeda', disabled=False)
                window['-STOP-'].update(disabled=False)
                window['-LOG_OUTPUT-'].update('') # Kosongkan log saat memulai
                
                stop_event.clear()
                pause_event.set()
                
                automation_thread = threading.Thread(target=run_automation, args=(username, password, pin, data_file, window), daemon=True)
                automation_thread.start()

        elif event == '-PAUSE-':
            if pause_event.is_set():
                pause_event.clear()
                window.write_event_value('-UPDATE_STATUS-', '⏸ Proses dijeda...')
                window['-PAUSE-'].update(text='▶️ Lanjutkan')
            else:
                pause_event.set()
                window.write_event_value('-UPDATE_STATUS-', '▶️ Proses dilanjutkan...')
                window['-PAUSE-'].update(text='⏸ Jeda')
        elif event == '-TOGGLE_PASSWORD-':
            current_show = window['-PASSWORD-'].Widget.cget('show')
            if current_show == '*':
                window['-PASSWORD-'].Widget.config(show='')
                window['-TOGGLE_PASSWORD-'].update('🙈')
            else:
                window['-PASSWORD-'].Widget.config(show='*')
                window['-TOGGLE_PASSWORD-'].update('👁️')

        elif event == '-TOGGLE_PIN-':
            current_show = window['-PIN-'].Widget.cget('show')
            if current_show == '*':
                window['-PIN-'].Widget.config(show='')
                window['-TOGGLE_PIN-'].update('🙈')
            else:
                window['-PIN-'].Widget.config(show='*')
                window['-TOGGLE_PIN-'].update('👁️')
        
        elif event == '-STOP-':
            stop_event.set()
            pause_event.set()
            window['-START-'].update(disabled=False)
            window['-PAUSE-'].update(disabled=True)
            window['-STOP-'].update(disabled=True)
            window.write_event_value('-UPDATE_STATUS-', '❌ Proses dihentikan...')

        elif event == '-RESET-':
            save_progress(0)
            window['-PROGRESS_BAR-'].update(0)
            window.write_event_value('-UPDATE_STATUS-', '🔄 Progres direset ke 0.')
            window['-LOG_OUTPUT-'].update('')
            
        elif event == '-UPDATE_STATUS-':
            window['-STATUS-'].update(values[event])

        elif event == '-LOG_RESULT-':
            window['-LOG_OUTPUT-'].update(values[event] + '\n', append=True)

        elif event == '-ERROR-':
            sg.popup_error(values[event])
            window['-START-'].update(disabled=False)
            window['-PAUSE-'].update(disabled=True)
            window['-STOP-'].update(disabled=True)
            window['-STATUS-'].update('Selesai dengan kesalahan.')

        elif event == '-FINISH_AUTOMATION-':
            window['-START-'].update(disabled=False)
            window['-PAUSE-'].update(disabled=True)
            window['-STOP-'].update(disabled=True)

    window.close()

if __name__ == "__main__":
    create_gui()