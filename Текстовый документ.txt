import tkinter as tk
from tkinter import messagebox, ttk 
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
import os
from datetime import date, timedelta
import glob

# --- Global Sozlamalar ---
SPINBOX_FONT = ('Arial', 14)
FIELD_WIDTH = 10 
NORMS = {
    'yelka': 50, 
    'kuch': 50,  
    'bilak': 10    
}

section_buttons = {}      
section_status_labels = {}
CURRENT_SESSION_BOOKS = set() 

# --- TAYMER UCHUN GLOBAL O'ZGARUVCHILAR ---
timer_running = False
timer_seconds = 0
timer_job = None
timer_label = None 
timer_section_combobox = None
save_time_button = None
timer_window = None # Taymerning toplevel oynasini ushlab turish uchun

# --- YORDAMCHI FUNKSIYALAR (Nollarni avtomatik tozalash uchun) ---

def clear_on_focus(event):
    """
    Focus tushganda yoki yozish boshlanganda "0" (yoki "00") matnini o'chiradi.
    """
    widget = event.widget
    current_value = widget.get().strip()
    
    # Faqat "0" yoki "00" bo'lsa tozalash
    if current_value in ["0", "00", "00:00:00"]:
        widget.delete(0, tk.END)

def restore_zero_on_focusout(event):
    """
    Focus chiqqanda maydon bo'sh bo'lsa, "0" ni qayta tiklaydi.
    """
    widget = event.widget
    if not widget.get().strip():
        # Spinboxlar formatiga qarab 0 yoki 00 ni tiklash
        if 'format' in widget.config() and widget.cget('format') == "%02.0f":
             widget.insert(0, "00")
        else:
             widget.insert(0, "0")

# --- Boshqa YORDAMCHI FUNKSIYALAR ---

def get_time_format(h_entry, m_entry, s_entry):
    h_str = h_entry.get().strip() if h_entry.get().strip() else "0"
    m_str = m_entry.get().strip() if m_entry.get().strip() else "0"
    s_str = s_entry.get().strip() if s_entry.get().strip() else "0"
    try: h = int(h_str); m = int(m_str); s = int(s_str)
    except ValueError: return ""
    if h == 0 and m == 0 and s == 0: return "00:00:00" # Hech qanday vaqt kiritilmagan bo'lsa
    return f"{h:02d}:{m:02d}:{s:02d}"

def get_remaining_time_str(h_tot, m_tot, s_tot, h_cur, m_cur, s_cur):
    def val(entry):
        try: v = int(entry.get()); return v if v >= 0 else 0
        except: return 0
    total = (val(h_tot)*3600) + (val(m_tot)*60) + val(s_tot)
    current = (val(h_cur)*3600) + (val(m_cur)*60) + val(s_cur)
    rem = total - current
    if rem < 0: rem = 0
    return f"{rem//3600:02d}:{(rem%3600)//60:02d}:{rem%60:02d}"

def get_number_or_empty(entry_widget):
    val = entry_widget.get().strip()
    if not val or val == "0" or val == "00": return "" # "0" bo'lsa bo'sh deb qabul qilamiz
    try: return str(int(val))
    except ValueError: return ""

# --- TAYMER FUNKSIYALARI ---

def update_timer():
    """Taymerni har soniyada yangilaydi."""
    global timer_seconds, timer_job, timer_running, timer_label
    if timer_running:
        timer_seconds += 1
        h = timer_seconds // 3600
        m = (timer_seconds % 3600) // 60
        s = timer_seconds % 60
        
        time_str = f"{h:02d}:{m:02d}:{s:02d}"
        if timer_label:
            timer_label.config(text=time_str)
        
        # 1000ms (1 sekund) dan keyin funksiyani qayta chaqirish
        timer_job = timer_label.after(1000, update_timer)

def start_timer():
    """Taymerni ishga tushiradi."""
    global timer_running, timer_section_combobox, save_time_button
    if not timer_running:
        if not timer_section_combobox or not timer_section_combobox.get() or timer_section_combobox.get() == "Tanlang...":
             messagebox.showwarning("Ogohlantirish", "Iltimos, avval taymerni qaysi bo'lim uchun ishlatishni tanlang!")
             return
        timer_running = True
        timer_section_combobox.config(state=tk.DISABLED)
        update_timer()
        save_time_button.config(state=tk.DISABLED)

def stop_timer():
    """Taymerni to'xtatadi va 'Vaqtni saqlash' tugmasini faollashtiradi."""
    global timer_running, timer_job, timer_label, timer_section_combobox, save_time_button
    if timer_running:
        timer_running = False
        if timer_job:
            timer_label.after_cancel(timer_job)
            timer_job = None
        
        # Taymer to'xtatilganda, vaqt bo'lsa, comboboxni enable qilish shart emas.
        # Vaqt saqlangandan keyin reset_timer()da enable bo'ladi.
        # timer_section_combobox.config(state='readonly')
        save_time_button.config(state=tk.NORMAL)
        messagebox.showinfo("Taymer", f"Taymer to'xtatildi.\nDavomiyligi: {timer_label.cget('text')}\n\n'Vaqtni saqlash' tugmasini bosing.")

def reset_timer():
    """Taymerni nolga qaytaradi."""
    global timer_running, timer_seconds, timer_job, timer_label, timer_section_combobox, save_time_button
    
    # Agar ishlayotgan bo'lsa to'xtatish
    if timer_job:
        timer_label.after_cancel(timer_job)
        timer_job = None
        
    timer_running = False
    timer_seconds = 0
    if timer_label:
        timer_label.config(text="00:00:00")
        
    if timer_section_combobox:
        timer_section_combobox.set('Tanlang...') # Bo'limni tozalash
        timer_section_combobox.config(state='readonly')
    if save_time_button:
        save_time_button.config(state=tk.DISABLED)
    messagebox.showinfo("Taymer", "Taymer nollandi.")

def save_timer_to_section():
    """Hisoblangan vaqtni tanlangan bo'lim oynasiga avtomatik kiritadi."""
    global timer_seconds, timer_window
    
    selected_section = timer_section_combobox.get()
    
    if not selected_section or selected_section == "Tanlang...":
        messagebox.showwarning("Ogohlantirish", "Iltimos, avval vaqtni saqlamoqchi bo'lgan bo'limni tanlang.")
        return
        
    if timer_seconds == 0:
        messagebox.showwarning("Ogohlantirish", "Saqlash uchun hisoblangan vaqt nolga teng.")
        return
        
    # Bo'lim oynasini ochish
    create_section_window(selected_section, timer_time_seconds=timer_seconds)
    
    # Saqlangandan keyin taymerni nolga qaytarishni so'rash
    if messagebox.askyesno("Taymer", "Vaqtni saqlash uchun tanlangan bo'lim oynasi ochildi.\n\nSaqlashdan so'ng taymerni tozalaysizmi?"):
        reset_timer()
        if timer_window:
            timer_window.destroy() # Taymer oynasini yopish
            
def handle_timer_window_close():
    """Taymer oynasi yopilganda to'xtatish va tozalash."""
    global timer_running, timer_job, timer_window
    if timer_running:
        # Ishlayotgan taymerni to'xtatish
        stop_timer()
    
    # Global o'zgaruvchilarni tozalash (agar kerak bo'lsa)
    global timer_seconds, timer_label, timer_section_combobox, save_time_button
    timer_seconds = 0
    timer_label = None
    timer_section_combobox = None
    save_time_button = None
    
    if timer_window:
        timer_window.destroy()
        timer_window = None

# --- Taymer Oynasini Yaratish ---

def create_timer_window():
    """
    Taymerni va uning boshqaruv elementlarini alohida Toplevel oynada yaratadi.
    """
    global timer_window, timer_label, timer_section_combobox, save_time_button
    global timer_running, timer_seconds

    # Agar oyna allaqachon mavjud bo'lsa, uni oldinga olib chiqish
    if timer_window and timer_window.winfo_exists():
        timer_window.lift()
        return

    # Oynani yaratish va global o'zgaruvchiga saqlash
    
    try:
        # start_menu global obyektiga murojaat qilish
        root_parent = start_menu 
    except NameError:
        # Agar start_menu yaratilmagan bo'lsa (lekin bu to'g'ri kodda sodir bo'lmaydi)
        return

    timer_window = tk.Toplevel(root_parent)
    timer_window.title("⏱ Vaqt Hisoblagich")
    timer_window.geometry("380x250")
    timer_window.resizable(False, False)
    
    frame = tk.Frame(timer_window, padx=10, pady=10)
    frame.pack(padx=10, pady=10)
    
    # Oyna yopilganda maxsus funksiyani chaqirish
    timer_window.protocol("WM_DELETE_WINDOW", handle_timer_window_close)

    all_sections = ["📚 Kitob o'qish", "💡 Manaviy vaqt", "🇷🇺 Rus tili o'rganish", "💪 Jismoniy mashqlar", "🕌 Sura yodlash"]

    # Bo'lim tanlash
    tk.Label(frame, text="Taymer Bo'limi:", font=("Arial", 10)).pack(pady=(5, 0))
    timer_section_combobox = ttk.Combobox(frame, 
                                         values=all_sections, 
                                         state="readonly", width=25, font=("Arial", 10, "bold"))
    timer_section_combobox.set("Tanlang...")
    timer_section_combobox.pack(pady=(0, 10))


    # Vaqt ko'rsatiladigan qism
    timer_label = tk.Label(frame, text="00:00:00", font=("Arial", 28, "bold"), fg="#D32F2F")
    timer_label.pack(pady=(5, 10))
    
    # Agar taymer ishlayotgan bo'lsa, uni davom ettirish
    if timer_running:
        h = timer_seconds // 3600
        m = (timer_seconds % 3600) // 60
        s = timer_seconds % 60
        timer_label.config(text=f"{h:02d}:{m:02d}:{s:02d}")
        
    else:
        timer_label.config(text="00:00:00")
        
    if timer_running and timer_section_combobox:
        # Taymer ishlayotgan bo'lsa, comboboxni disable qilish
        if timer_section_combobox.winfo_exists():
             timer_section_combobox.config(state=tk.DISABLED)
        
    # Boshqaruv tugmalari joylashgan Frame
    timer_control_frame = tk.Frame(frame)
    timer_control_frame.pack(pady=5)

    tk.Button(timer_control_frame, text="▶ Boshlash", command=start_timer, bg="#64DD17", fg="white", font=("Arial", 10, "bold"), width=10).pack(side=tk.LEFT, padx=5)
    tk.Button(timer_control_frame, text="❚❚ To'xtatish", command=stop_timer, bg="#FFD600", fg="black", font=("Arial", 10, "bold"), width=10).pack(side=tk.LEFT, padx=5)
    tk.Button(timer_control_frame, text="↺ Nolga", command=reset_timer, bg="#2196F3", fg="white", font=("Arial", 10, "bold"), width=10).pack(side=tk.LEFT, padx=5)

    # Vaqtni bo'limga saqlash tugmasi
    save_time_button = tk.Button(timer_window, text="💾 Vaqtni saqlash", command=save_timer_to_section, 
                                 bg="#00BCD4", fg="white", font=("Arial", 10, "bold"), width=30)
    # Agar taymer ishlamayotgan bo'lsa va vaqt bor bo'lsa, tugmani yoqish. Aks holda o'chirish
    if not timer_running and timer_seconds > 0:
         save_time_button.config(state=tk.NORMAL)
    else:
         save_time_button.config(state=tk.DISABLED)

    save_time_button.pack(pady=(0, 10))

    timer_window.transient(root_parent)


# --- Yordamchi fayl-boshqaruv funksiyalari ---

def get_yuksalish_folder():
    return os.path.join(os.path.expanduser('~'), 'Desktop', 'Yuksalish')

def read_physical_data_from_word():
    fayl = os.path.join(get_yuksalish_folder(), f"{date.today().strftime('%d.%m.%Y')}.docx")
    res = {'yelka': 0, 'kuch': 0, 'bilak': 0}
    if not os.path.exists(fayl): return res
    try:
        doc = Document(fayl)
        for t in doc.tables:
            if t.rows and len(t.rows[0].cells) > 0 and "Yelka mashqi" in t.rows[0].cells[0].text:
                for r in t.rows:
                    k, v = r.cells[0].text, r.cells[1].text
                    if "Yelka" in k: res['yelka'] = int(v) if v.isdigit() else 0
                    elif "Kuch" in k: res['kuch'] = int(v) if v.isdigit() else 0
                    elif "Bilak" in k: res['bilak'] = int(v) if v.isdigit() else 0
    except: pass
    return res

# --- KITOB PROGRESSINI HISOBLASH FUNKSIYASI ---
def get_all_book_progress():
    """
    Barcha Word fayllarini tekshirib, har bir noyob kitob uchun 
    umumiy betlar soni va oxirgi o'qilgan betlar sonini yig'adi.
    """
    papka = get_yuksalish_folder()
    
    # Eng yangi o'qilgan betlarni saqlash uchun lug'at
    # Format: {'Kitob nomi (pastki harflarda)': {'total': int, 'read': int}}
    book_progress = {}
    
    # Barcha fayllarni sana bo'yicha saralash uchun yig'ish (eskidan yangiga)
    file_list = glob.glob(os.path.join(papka, "*.docx"))
    file_list.sort(key=os.path.getmtime) 

    for fayl in file_list:
        try:
            doc = Document(fayl)
            for t in doc.tables:
                is_book_table = False
                temp_data = {}
                
                # Jadvallarni aniqlashda ehtiyotkor bo'lish
                if t.rows and len(t.rows) > 1:
                    try:
                        if t.rows[0].cells and len(t.rows[0].cells) > 0 and "Kitob nomi" in t.rows[0].cells[0].text:
                             is_book_table = True
                    except:
                        # Ba'zida `t.rows[0].cells` xato berishi mumkin
                        continue 
                        
                if is_book_table:
                    current_book_name = ""
                    for r in t.rows:
                        # Faqat 2 ta katakli qatorlarni tekshirish
                        if len(r.cells) < 2: continue 
                        key = r.cells[0].text.strip()
                        value = r.cells[1].text.strip()
                        
                        if key == "Kitob nomi":
                            current_book_name = value.strip().lower()
                        elif key == "Betlar soni":
                            try: temp_data['total'] = int(value)
                            except ValueError: temp_data['total'] = 0
                        elif key == "O'qilgan betlar": 
                            try: temp_data['read'] = int(value)
                            except ValueError: temp_data['read'] = 0
                    
                    if current_book_name and temp_data.get('total', 0) > 0:
                        # Har doim eng yangi ma'lumotni yangilash
                        book_progress[current_book_name] = {
                            'total': temp_data['total'], 
                            'read': temp_data['read']
                        }

        except Exception:
            continue
            
    # Umumiy foizni hisoblash
    total_all_pages = sum(data['total'] for data in book_progress.values())
    total_read_pages = sum(data['read'] for data in book_progress.values())
    
    overall_percentage = 0
    if total_all_pages > 0:
        overall_percentage = min(100, round((total_read_pages / total_all_pages) * 100))
        
    return overall_percentage, total_read_pages, total_all_pages

def read_previous_sura_data():
    kechagi_sana = date.today() - timedelta(days=1)
    kechagi_sana_str = kechagi_sana.strftime("%d.%m.%Y")
    fayl = os.path.join(get_yuksalish_folder(), f"{kechagi_sana_str}.docx")
    data = {'sura_nomi': '', 'oyat_soni': 0, 'yodlangan_oyat': 0}
    if not os.path.exists(fayl): return data
    try:
        doc = Document(fayl)
        for t in doc.tables:
            is_sura_table = False
            temp_data = {}
            if t.rows and len(t.rows[0].cells) > 0 and "Sura nomi" in t.rows[0].cells[0].text:
                 is_sura_table = True
            if is_sura_table:
                for r in t.rows:
                    if len(r.cells) < 2: continue 
                    key = r.cells[0].text.strip()
                    value = r.cells[1].text.strip()
                    if key == "Sura nomi": temp_data['sura_nomi'] = value
                    elif key == "Oyatlar soni":
                        try: temp_data['oyat_soni'] = int(value)
                        except ValueError: pass
                    elif key == "Yodlangan oyatlar":
                        try: temp_data['yodlangan_oyat'] = int(value)
                        except ValueError: pass
                if temp_data.get('sura_nomi'):
                    data['sura_nomi'] = temp_data['sura_nomi']
                    data['oyat_soni'] = temp_data.get('oyat_soni', 0)
                    data['yodlangan_oyat'] = temp_data.get('yodlangan_oyat', 0)
                    return data
    except Exception as e:
        pass
    return data

def calculate_physical_progress(data=None):
    if data is None: current_data = read_physical_data_from_word()
    else: current_data = data
    results = {}; current_total_value = 0; norm_total_value = 0
    for key, norm in NORMS.items():
        current = current_data.get(key, 0)
        percentage = 0
        if norm > 0: percentage = min(100, round((current / norm) * 100))
        results[key] = {'current': current, 'norm': norm, 'percentage': percentage}
        current_total_value += current; norm_total_value += norm
    average_progress = round((current_total_value / norm_total_value) * 100) if norm_total_value > 0 else 0
    return results, average_progress

def get_completed_sections_list():
    bugungi_sana = date.today(); sana_str = bugungi_sana.strftime("%d.%m.%Y")
    desktop_yoli = get_yuksalish_folder()
    to_liq_yol = os.path.join(desktop_yoli, f"{sana_str}.docx")
    completed = []
    
    # 1. Word faylidagi ✅ belgilarni tekshirish
    if os.path.exists(to_liq_yol):
        try:
            doc = Document(to_liq_yol)
            for p in doc.paragraphs:
                text = p.text.strip()
                if "✅" in text:
                    # Aniq bo'lim nomini ajratib olish
                    if "Kitob o'qish" in text: completed.append("📚 Kitob o'qish")
                    elif "Manaviy vaqt" in text: completed.append("💡 Manaviy vaqt")
                    elif "Rus tili" in text: completed.append("🇷🇺 Rus tili o'rganish")
                    elif "Sura yodlash" in text: completed.append("🕌 Sura yodlash")
                    if "Jismoniy" in text: completed.append("💪 Jismoniy mashqlar")
            
            # 2. "Manaviy vaqt" ni alohida tekshirish (agar yuqorida aniqlanmagan bo'lsa)
            if "💡 Manaviy vaqt" not in completed:
                for table in doc.tables:
                    try:
                        for row in table.rows:
                            # Table ichida "Qolgan vaqt" 00:00:00 bo'lsa
                            if len(row.cells) >= 2 and "Qolgan vaqt" in row.cells[0].text and "00:00:00" in row.cells[1].text:
                                completed.append("💡 Manaviy vaqt"); break
                        if "💡 Manaviy vaqt" in completed: break
                    except: continue
            
            # 3. "Jismoniy mashqlar" ni alohida tekshirish (agar yuqorida aniqlanmagan bo'lsa)
            if "💪 Jismoniy mashqlar" not in completed:
                _, average_progress = calculate_physical_progress()
                if average_progress >= 100: completed.append("💪 Jismoniy mashqlar")

        except Exception as e:
            pass
            
    # Agar fayl mavjud bo'lmasa, faqat jismoniy progressni tekshirish
    if not os.path.exists(to_liq_yol) and "💪 Jismoniy mashqlar" not in completed:
        _, average_progress = calculate_physical_progress()
        if average_progress >= 100: completed.append("💪 Jismoniy mashqlar")
        
    return completed

def update_menu_checkmarks():
    # start_menu global obyektiga murojaat qilish
    global start_menu
    if not start_menu.winfo_exists(): return
    
    bajarilganlar = get_completed_sections_list()
    
    # Kitob o'qish progress ma'lumotlarini yuklash (Faqat hisobot uchun kerak)
    book_percentage, read_pages, total_pages = get_all_book_progress()

    for section_name in section_buttons.keys():
        btn = section_buttons[section_name]
        lbl = section_status_labels[section_name]
        
        if section_name in bajarilganlar:
            lbl.config(text="✅")
            btn.config(bg="#DCEDC8") 
        else:
            lbl.config(text="")
            btn.config(bg="#F0F0F0") 


def delete_existing_section(doc, header_text):
    p_to_remove = None
    for p in doc.paragraphs:
        if p.text.strip().startswith(header_text): p_to_remove = p; break
    if p_to_remove: p_to_remove._element.getparent().remove(p_to_remove._element)
    keywords = {"📚 Kitob o'qish": "Kitob nomi", "💡 Manaviy vaqt": "Vidio nomi", "🇷🇺 Rus tili o'rganish": "So'zlar mavzusi", "💪 Jismoniy mashqlar": "Yelka mashqi", "🕌 Sura yodlash": "Sura nomi"}
    target_key = keywords.get(header_text, "")
    if target_key:
        table_to_remove = None
        for table in doc.tables:
            for row in table.rows:
                if row.cells and len(row.cells) > 0 and target_key in row.cells[0].text: 
                    table_to_remove = table; break
            if table_to_remove: break
        if table_to_remove: table_to_remove._element.getparent().remove(table_to_remove._element)

def add_data_table(doc, header_text, data_pairs, is_completed):
    final_header = header_text + " ✅" if is_completed else header_text
    heading = doc.add_heading(final_header, level=2)
    heading.paragraph_format.space_before = Pt(12); heading.paragraph_format.space_after = Pt(5)
    run = heading.runs[0]
    run.font.color.rgb = RGBColor(34, 139, 34) if is_completed else RGBColor(46, 116, 181)
    table = doc.add_table(rows=0, cols=2); table.style = 'Table Grid'; table.autofit = False 
    table.columns[0].width = Inches(2.0); table.columns[1].width = Inches(4.0) 
    for key, value in data_pairs:
        # Faqat bo'sh bo'lmagan ma'lumotlarni saqlash (maxsus holatlar bilan)
        if (value and value.strip() and value.strip() not in ["0", "00:00:00"]) or \
           (key == "Qolgan oyatlar" and value == "0") or \
           (key in ["Betlar soni", "O'qilgan betlar", "So'zlar soni", "Yodlangan so'zlar"] and value.strip() != "0") or \
           key in ["Vaqt sarflandi", "Kitob nomi", "So'zlar mavzusi", "Sura nomi"]:
            row_cells = table.add_row().cells
            p1 = row_cells[0].paragraphs[0]; r1 = p1.add_run(key); r1.bold = True
            r1.font.color.rgb = RGBColor(0, 51, 102) 
            p2 = row_cells[1].paragraphs[0]; r2 = p2.add_run(value); r2.font.size = Pt(11)

def update_or_add_info_table(hujjat, info_type, data_list, is_completed):
    if info_type == "book": header = "📚 Kitob o'qish"; labels = ["Kitob nomi", "Kitob muallifi", "Betlar soni", "O'qilgan betlar", "Vaqt sarflandi"] 
    elif info_type == "video": header = "💡 Manaviy vaqt"; labels = ["Vidio nomi", "Vidio umumiy vaqti", "Ko'rilgan vaqti", "Qolgan vaqt", "Vaqt sarflandi"] 
    elif info_type == "russian": header = "🇷🇺 Rus tili o'rganish"; labels = ["So'zlar mavzusi", "So'zlar soni", "Yodlangan so'zlar", "Vaqt sarflandi"]
    elif info_type == "physical": header = "💪 Jismoniy mashqlar"; labels = ["Yelka mashqi", "Kuch mashqi", "Bilak mashqi", "Vaqt sarflandi"]
    elif info_type == "sura": header = "🕌 Sura yodlash"; labels = ["Sura nomi", "Oyatlar soni", "Yodlangan oyatlar", "Qolgan oyatlar", "Vaqt sarflandi"] 
    else: return hujjat
    data_pairs = []
    count = min(len(data_list), len(labels))
    for i in range(count): data_pairs.append((labels[i], data_list[i]))
    
    # Ma'lumot kiritilgan bo'lsa tekshiruv
    data_entered = False
    for key, val in data_pairs:
        if val and val.strip() and val.strip() not in ["0", "00:00:00"]:
             data_entered = True; break
        # Nomlar yoki 0 dan farqli sonlar kiritilganini tekshirish
        if key in ["Kitob nomi", "So'zlar mavzusi", "Sura nomi"] and val.strip():
             data_entered = True; break
        if key in ["Betlar soni", "O'qilgan betlar", "So'zlar soni", "Yodlangan so'zlar"] and val.strip() != "0":
             data_entered = True; break
    
    if not data_entered:
        return hujjat
        
    delete_existing_section(hujjat, header)
    add_data_table(hujjat, header, data_pairs, is_completed)
    return hujjat

# --- ASOSIY SAQLASH FUNKSIYASI ---

def save_data_to_word(info_type, data_entries, window_to_close):
    global CURRENT_SESSION_BOOKS
    data_list = []; current_physical_data = {}; qolgan_vaqt = ""; is_completed = False 

    # Taymer vaqtini olish (agar mavjud bo'lsa)
    sarflangan_vaqt = data_entries.get('sarflangan_vaqt', '')
    if isinstance(sarflangan_vaqt, tk.Entry):
         sarflangan_vaqt = sarflangan_vaqt.get().strip()

    if info_type == "book":
        book_name = data_entries['kitob'].get().strip() 
        total_pages_str = get_number_or_empty(data_entries['total_pages'])
        read_pages_str = get_number_or_empty(data_entries['read_pages'])
        
        current_total = int(total_pages_str or 0)
        current_read = int(read_pages_str or 0)

        if current_read > current_total:
            messagebox.showerror("Xatolik", "O'qilgan betlar soni umumiy betlar sonidan oshib ketmasligi kerak! Iltimos, ma'lumotni to'g'rilang.")
            return

        data_list = [book_name, data_entries['muallif'].get().strip(), total_pages_str, read_pages_str, sarflangan_vaqt]
        
        if not book_name.strip() and current_total == 0 and current_read == 0 and not sarflangan_vaqt.strip():
             messagebox.showwarning("Ogohlantirish", "Saqlash uchun hech qanday ma'lumot kiritilmadi!")
             return
        
        # Kitob nomini eslab qolish
        if book_name: CURRENT_SESSION_BOOKS.add(book_name)
             
        if current_total > 0 and current_read >= current_total:
            is_completed = True
            messagebox.showinfo("Muvaffaqiyat", "Kitob to'liq o'qildi. Avtomatik ✅ qo'yildi.")
        elif book_name.strip() or current_read > 0 or sarflangan_vaqt.strip():
             is_completed = False
             messagebox.showinfo("Saqlandi", f"Ma'lumotlar saqlandi ({current_read} / {current_total} bet). To'liq bajarilganligi belgisi qo'yilmadi.")
        else:
             messagebox.showwarning("Ogohlantirish", "Saqlash uchun hech qanday ma'lumot kiritilmadi!")
             return
        
    elif info_type == "video":
        h_tot = data_entries['umumiy_h']; m_tot = data_entries['umumiy_m']; s_tot = data_entries['umumiy_s']
        h_cur = data_entries['korilgan_h']; m_cur = data_entries['korilgan_m']; s_cur = data_entries['korilgan_s']
        
        total_seconds = int(h_tot.get() or 0) * 3600 + int(m_tot.get() or 0) * 60 + int(s_tot.get() or 0)
        current_seconds = int(h_cur.get() or 0) * 3600 + int(m_cur.get() or 0) * 60 + int(s_cur.get() or 0)
        
        if total_seconds > 0 and current_seconds > total_seconds:
             messagebox.showerror("Xatolik", "Ko'rilgan vaqt umumiy vaqtdan oshib ketmasligi kerak! Iltimos, ma'lumotni to'g'rilang.")
             return 
             
        qolgan_vaqt = get_remaining_time_str(h_tot, m_tot, s_tot, h_cur, m_cur, s_cur)
        data_list = [
            data_entries['nomi'].get().strip(),
            get_time_format(h_tot, m_tot, s_tot),
            get_time_format(h_cur, m_cur, s_cur),
            qolgan_vaqt,
            sarflangan_vaqt 
        ]
        
        if not data_list[0].strip() and total_seconds == 0 and current_seconds == 0 and not sarflangan_vaqt.strip():
            messagebox.showwarning("Ogohlantirish", "Saqlash uchun hech qanday ma'lumot kiritilmadi!")
            return
            
        umumiy_vaqt = data_list[1]
        if qolgan_vaqt == "00:00:00" and umumiy_vaqt != "00:00:00": 
            is_completed = True
            messagebox.showinfo("Muvaffaqiyat", "Manaviy vaqt to'liq ko'rildi. Avtomatik ✅ qo'yildi.")
        else: 
            is_completed = False
            messagebox.showinfo("Saqlandi", f"Ma'lumotlar saqlandi. Qolgan vaqt: {qolgan_vaqt}. Vazifa to'liq bajarilganligi belgisi qo'yilmadi.")
        
    elif info_type == "russian":
        total_words_str = get_number_or_empty(data_entries['soni'])
        memorized_words_str = get_number_or_empty(data_entries['yodlangan'])
        current_total = int(total_words_str or 0)
        current_memorized = int(memorized_words_str or 0)
        
        if current_memorized > current_total:
            messagebox.showerror("Xatolik", "Yodlangan so'zlar soni umumiy so'zlar sonidan oshib ketmasligi kerak! Iltimos, ma'lumotni to'g'rilang.")
            return
            
        data_list = [data_entries['mavzu'].get().strip(), total_words_str, memorized_words_str, sarflangan_vaqt]
        
        if not data_list[0].strip() and current_memorized == 0 and current_total == 0 and not sarflangan_vaqt.strip():
            messagebox.showwarning("Ogohlantirish", "Saqlash uchun hech qanday ma'lumot kiritilmadi!")
            return
            
        if current_total > 0 and current_memorized >= current_total:
            is_completed = True
            messagebox.showinfo("Muvaffaqiyat", "Rus tili bo'limi TO'LIQ bajarildi (Yodlangan = Umumiy). Avtomatik ✅ qo'yildi.")
        else:
            is_completed = False # Faqat progress saqlanadi
            messagebox.showinfo("Saqlandi", f"Ma'lumotlar saqlandi ({current_memorized} / {current_total} so'z). To'liq bajarilganligi belgisi qo'yilmadi (Progress).")
        
    elif info_type == "physical":
        data_list = [get_number_or_empty(data_entries['yelka']), get_number_or_empty(data_entries['kuch']), get_number_or_empty(data_entries['bilak']), sarflangan_vaqt]
        current_physical_data = {
            'yelka': int(get_number_or_empty(data_entries['yelka']) or 0),
            'kuch': int(get_number_or_empty(data_entries['kuch']) or 0),
            'bilak': int(get_number_or_empty(data_entries['bilak']) or 0)
        }
        
        if current_physical_data['yelka'] == 0 and current_physical_data['kuch'] == 0 and current_physical_data['bilak'] == 0 and not sarflangan_vaqt.strip():
             messagebox.showwarning("Ogohlantirish", "Saqlash uchun hech qanday ma'lumot kiritilmadi!")
             return
             
        _, current_progress = calculate_physical_progress(data=current_physical_data)
        if current_progress >= 100: 
            is_completed = True
            messagebox.showinfo("Muvaffaqiyat", f"Jismoniy mashqlar normasi ({current_progress}%) bajarildi va saqlandi.")
        else: 
            is_completed = False
            messagebox.showinfo("Saqlandi", f"Ma'lumotlar saqlandi (Progress: {current_progress}%). Normaga yetilmadi.")
        
    elif info_type == "sura":
        sura_nomi = data_entries['sura_nomi'].get().strip()
        oyat_soni_str = get_number_or_empty(data_entries['oyat_soni'])
        yodlangan_oyat_str = get_number_or_empty(data_entries['yodlangan_oyat'])
        current_total = int(oyat_soni_str or 0)
        current_memorized = int(yodlangan_oyat_str or 0)
        if current_memorized > current_total:
            messagebox.showerror("Xatolik", "Yodlangan oyatlar soni umumiy oyatlar sonidan oshib ketmasligi kerak! Iltimos, ma'lumotni to'g'rilang.")
            return
        qolgan_oyat = max(0, current_total - current_memorized)
        data_list = [sura_nomi, oyat_soni_str, yodlangan_oyat_str, str(qolgan_oyat), sarflangan_vaqt]
        
        if not sura_nomi and current_total == 0 and current_memorized == 0 and not sarflangan_vaqt.strip():
            messagebox.showwarning("Ogohlantirish", "Saqlash uchun hech qanday ma'lumot kiritilmadi!")
            return

        if current_total > 0 and qolgan_oyat == 0:
            is_completed = True
            messagebox.showinfo("Muvaffaqiyat", "Sura to'liq yodlandi. Avtomatik ✅ qo'yildi.")
        else:
            is_completed = False
            messagebox.showinfo("Saqlandi", f"Ma'lumotlar saqlandi. Qolgan oyatlar: {qolgan_oyat}. Vazifa to'liq bajarilganligi belgisi qo'yilmadi.")

            
    # 3. Faylga yozish
    sana_str = date.today().strftime("%d.%m.%Y")
    papka = get_yuksalish_folder()
    fayl = os.path.join(papka, f"{sana_str}.docx")
    
    if not os.path.exists(papka): os.makedirs(papka)
    
    # Word fayl yaratish yoki ochish
    if os.path.exists(fayl):
        try: hujjat = Document(fayl)
        except: messagebox.showerror("Xatolik", "Faylni ochib bo'lmadi. U ochiq bo'lishi mumkin."); return
    else:
        hujjat = Document()
        hujjat.add_heading(f"Kunlik Hisobot ({sana_str})", 0).alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        hujjat.add_paragraph("-" * 30).alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    # Ma'lumot kiritilgan bo'lsa, jadvalni yangilaymiz yoki qo'shamiz
    hujjat = update_or_add_info_table(hujjat, info_type, data_list, is_completed)

    try:
        hujjat.save(fayl)
        update_menu_checkmarks()
        window_to_close.destroy()
    except Exception as e:
        messagebox.showerror("Xatolik", f"Saqlashda xato: {e}")

def delete_todays_file():
    fayl = os.path.join(get_yuksalish_folder(), f"{date.today().strftime('%d.%m.%Y')}.docx")
    if os.path.exists(fayl):
        if messagebox.askyesno("Tasdiqlash", "Bugungi faylni o'chirishni istaysizmi?"):
            try: os.remove(fayl); messagebox.showinfo("Bajarildi", "Bugungi hisobot fayli o'chirildi."); update_menu_checkmarks()
            except: messagebox.showerror("Xato", "Fayl ochiq bo'lgani uchun o'chirilmadi.")
    else: messagebox.showwarning("Xato", "Bugungi hisobot fayli topilmadi.")

# --- HISOBOT OYNASI FUNKSIYASI ---
def show_report_window():
    
    # start_menu global obyektiga murojaat qilish
    global start_menu
    if not start_menu.winfo_exists(): return
    
    # 1. Jismoniy progress
    progress_results, physical_average = calculate_physical_progress()
    
    # 2. Kitob o'qish progressi 
    book_percentage, read_pages, total_pages = get_all_book_progress()
    
    # 3. Bajarilgan bo'limlar ro'yxati
    completed_sections = get_completed_sections_list()
    all_sections = ["📚 Kitob o'qish", "💡 Manaviy vaqt", "🇷🇺 Rus tili o'rganish", "🕌 Sura yodlash"] 
    
    report_window = tk.Toplevel(start_menu)
    report_window.title(f"📊 Kunlik Hisobot: {date.today().strftime('%d.%m.%Y')}")
    report_window.resizable(False, False)
    
    frame = tk.Frame(report_window, padx=15, pady=15)
    frame.pack(padx=10, pady=10)

    # --- 1. Umumiy vazifalar progressi ---
    
    tk.Label(frame, text="🔔 Bajarilgan vazifalar:", font=("Arial", 14, "bold"), fg="#4CAF50").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))
    
    row_num = 1
    total_sections = len(all_sections) + 1 # +1 for Jismoniy
    completed_count = 0

    # --- Kitob o'qish natijasi (Protsent bilan) ---
    book_status = "✅ Bajarildi" if "📚 Kitob o'qish" in completed_sections else "❌ Kutilmoqda"
    book_color = "#4CAF50" if "📚 Kitob o'qish" in completed_sections else "red"
    book_detail = f"{book_status} ({book_percentage}%)" # Faqat foizni ko'rsatish
    
    tk.Label(frame, text="📚 Kitob o'qish:", font=("Arial", 11, "bold")).grid(row=row_num, column=0, sticky="w", padx=5, pady=2)
    
    # Eslatma: O'qilgan betlar/Umumiy betlar ma'lumotlari olib tashlandi, faqat % qoldi.
    if total_pages > 0 or book_percentage > 0 or "📚 Kitob o'qish" in completed_sections:
        if "📚 Kitob o'qish" in completed_sections: completed_count += 1
        
        # Bajarilganlik holati va foizi
        status_text = "✅ Bajarildi" if "📚 Kitob o'qish" in completed_sections else "❌ Kutilmoqda"
        detail_text = f"{status_text} ({book_percentage}%)"
        
        tk.Label(frame, text=detail_text, font=("Arial", 11, "bold"), fg=book_color).grid(row=row_num, column=1, sticky="w", padx=5, pady=2)
    else:
        # Ma'lumot kiritilmagan bo'lsa
        tk.Label(frame, text="❌ Kiritilmadi", font=("Arial", 11, "bold"), fg="grey").grid(row=row_num, column=1, sticky="w", padx=5, pady=2)
        
    row_num += 1

    # Ro'yxatdagi boshqa bo'limlar (Kitob o'qishdan tashqari)
    for section in all_sections:
        if section == "📚 Kitob o'qish": continue
        
        status = "✅ Bajarildi" if section in completed_sections else "❌ Kutilmoqda"
        color = "#4CAF50" if section in completed_sections else "red"
        
        tk.Label(frame, text=section, font=("Arial", 11, "bold")).grid(row=row_num, column=0, sticky="w", padx=5, pady=2)
        tk.Label(frame, text=status, font=("Arial", 11, "bold"), fg=color).grid(row=row_num, column=1, sticky="w", padx=5, pady=2)
        
        if section in completed_sections: completed_count += 1
        row_num += 1
    
    # Jismoniy mashqlar natijasi
    physical_status = "✅ Bajarildi" if "💪 Jismoniy mashqlar" in completed_sections else "❌ Bajarilmadi"
    physical_color = "#4CAF50" if "💪 Jismoniy mashqlar" in completed_sections else "red"
    completed_count += 1 if "💪 Jismoniy mashqlar" in completed_sections else 0
    
    tk.Label(frame, text="💪 Jismoniy mashqlar:", font=("Arial", 11, "bold")).grid(row=row_num, column=0, sticky="w", padx=5, pady=2)
    tk.Label(frame, text=f"{physical_status} ({physical_average}%)", font=("Arial", 11, "bold"), fg=physical_color).grid(row=row_num, column=1, sticky="w", padx=5, pady=2)
    row_num += 1
    
    # Umumiy Progress
    overall_percentage = round((completed_count / total_sections) * 100) if total_sections > 0 else 0
    overall_color = "green" if overall_percentage == 100 else "blue"
    
    tk.Label(frame, text="---", fg="grey").grid(row=row_num, column=0, columnspan=2, pady=5)
    row_num += 1
    
    tk.Label(frame, text="Umumiy Progress:", font=("Arial", 12, "bold"), fg="black").grid(row=row_num, column=0, sticky="w", padx=5, pady=10)
    tk.Label(frame, text=f"{completed_count} / {total_sections} ({overall_percentage}%)", 
             font=("Arial", 14, "bold"), fg=overall_color).grid(row=row_num, column=1, sticky="w", padx=5, pady=10)

    report_window.transient(start_menu)

# --- GUI (Window Creation) ---
def create_section_window(section_name, timer_time_seconds=None):
    # start_menu global obyektiga murojaat qilish
    global start_menu
    if not start_menu.winfo_exists(): return
    
    window = tk.Toplevel(start_menu)
    window.title(section_name); window.resizable(False, False)
    frame = tk.Frame(window, padx=10, pady=10); frame.pack(padx=10, pady=10)
    entries = {}
    row_num_start = 0
    
    # --- Taymer vaqtini kiritish qismi (Barcha bo'limlar uchun qo'shildi) ---
    timer_time_str = ""
    if timer_time_seconds is not None and timer_time_seconds > 0:
        h = timer_time_seconds // 3600
        m = (timer_time_seconds % 3600) // 60
        s = timer_time_seconds % 60
        timer_time_str = f"{h:02d}:{m:02d}:{s:02d}"
        
        # Taymer ma'lumotini foydalanuvchiga ko'rsatish
        tk.Label(frame, text="⏱ Taymerdan vaqt:", fg="purple").grid(row=0, column=0, sticky="w", padx=5, pady=5)
        entries['sarflangan_vaqt'] = tk.Entry(frame, width=15, font=("Arial", 12, "bold"), fg="purple", justify='center')
        entries['sarflangan_vaqt'].grid(row=0, column=1, sticky="w", pady=5, columnspan=2)
        entries['sarflangan_vaqt'].insert(0, timer_time_str)
        entries['sarflangan_vaqt'].config(state='readonly') # O'zgartirib bo'lmasin
        
        tk.Label(frame, text="---", fg="grey").grid(row=1, column=0, columnspan=4, pady=5)
        row_num_start = 2 # Asosiy ma'lumotlar 2-qatordan boshlanadi
        messagebox.showinfo("Taymerdan o'tkazish", f"Hisoblangan vaqt ({timer_time_str}) kiritish oynasiga yozildi. Ma'lumotlarni to'ldirib, 'Saqlash'ni bosing.")
    else:
        # Agar taymer ishlatilmagan bo'lsa, bu maydon bo'sh bo'ladi
        entries['sarflangan_vaqt'] = ""
        
        
    # --- Asosiy bo'lim maydonlari ---
    
    if section_name == "📚 Kitob o'qish":
        
        def update_max_read_pages(*args):
            """Betlar soni o'zgarganda "O'qilgan betlar" Spinboxining maksimal qiymatini o'rnatadi."""
            try:
                total_pages_str = entries['total_pages_var'].get().strip()
                total_pages = int(total_pages_str) if total_pages_str.isdigit() else 0
                read_pages_str = entries['read_pages'].get().strip()
                current_read = int(read_pages_str) if read_pages_str.isdigit() else 0
                entries['read_pages'].config(to=max(total_pages, 0))
                if current_read > total_pages:
                    entries['read_pages'].delete(0, tk.END)
                    entries['read_pages'].insert(0, str(total_pages))
            except Exception:
                entries['read_pages'].config(to=0)
                
        r = row_num_start
        
        # Kitob nomi - Endi oddiy Entry maydoni
        tk.Label(frame, text="Kitob nomi:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['kitob'] = tk.Entry(frame, width=40)
        entries['kitob'].grid(row=r-1, column=1, sticky="ew", columnspan=2)
        
        # Avtomatik to'ldirish tugmasi olib tashlandi
        
        # Kitob muallifi
        tk.Label(frame, text="Kitob muallifi:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['muallif'] = tk.Entry(frame, width=40); entries['muallif'].grid(row=r-1, column=1, sticky="ew", columnspan=2)
        
        # Betlar soni (Umumiy)
        entries['total_pages_var'] = tk.StringVar(window)
        tk.Label(frame, text="Betlar soni:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['total_pages'] = tk.Spinbox(frame, from_=0, to=9999, width=FIELD_WIDTH, font=SPINBOX_FONT, 
                                            textvariable=entries['total_pages_var'], command=update_max_read_pages)
        entries['total_pages'].grid(row=r-1, column=1, sticky="w")
        entries['total_pages_var'].trace_add("write", update_max_read_pages)
        
        # O'qilgan betlar (Dinamik cheklangan)
        tk.Label(frame, text="O'qilgan betlar:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['read_pages'] = tk.Spinbox(frame, from_=0, to=9999, width=FIELD_WIDTH, font=SPINBOX_FONT)
        entries['read_pages'].grid(row=r-1, column=1, sticky="w")
        
        # Dastlabki qiymatlarni o'rnatish
        entries['total_pages_var'].set("0")
        entries['read_pages'].delete(0, tk.END)
        entries['read_pages'].insert(0, "0")
        update_max_read_pages() 
        
        # --- Nollarni tozalashni bog'lash ---
        entries['total_pages'].bind('<FocusIn>', clear_on_focus)
        entries['total_pages'].bind('<FocusOut>', restore_zero_on_focusout)
        entries['read_pages'].bind('<FocusIn>', clear_on_focus)
        entries['read_pages'].bind('<FocusOut>', restore_zero_on_focusout)

        bt = "book"; window.geometry("550x" + str(280 + (row_num_start*30))) 

    elif section_name == "💡 Manaviy vaqt":
        
        def update_time_limits(*args):
            try:
                # Yangilanish uchun stringvar'dan raqamlarni olish
                h_tot = int(entries['umumiy_h_var'].get() or 0)
                m_tot = int(entries['umumiy_m_var'].get() or 0)
                s_tot = int(entries['umumiy_s_var'].get() or 0)
                
                # Joriydagi qiymatlarni olish
                h_cur = int(entries['korilgan_h'].get() or 0)
                m_cur = int(entries['korilgan_m'].get() or 0)
                s_cur = int(entries['korilgan_s'].get() or 0)
                
                # Soatni cheklash
                max_h = max(h_tot, 0)
                entries['korilgan_h'].config(to=max_h)
                if h_cur > max_h: entries['korilgan_h'].set(max_h); h_cur = max_h 

                # Minutni cheklash
                if h_cur < h_tot: max_m = 59
                elif h_cur == h_tot: max_m = max(m_tot, 0)
                else: max_m = 0

                entries['korilgan_m'].config(to=max_m)
                if m_cur > max_m: entries['korilgan_m'].set(max_m); m_cur = max_m 

                # Sekundni cheklash
                if h_cur < h_tot or m_cur < m_tot: max_s = 59
                elif h_cur == h_tot and m_cur == m_tot: max_s = max(s_tot, 0)
                else: max_s = 0

                entries['korilgan_s'].config(to=max_s)
                if s_cur > max_s: entries['korilgan_s'].set(max_s) 
                
            except Exception:
                 # Xato bo'lsa default holatga qaytarish
                 for e in ['korilgan_h', 'korilgan_m', 'korilgan_s']: entries[e].config(to=99) 
        
        r = row_num_start
        entries['umumiy_h_var'] = tk.StringVar(window); entries['umumiy_m_var'] = tk.StringVar(window); entries['umumiy_s_var'] = tk.StringVar(window)
        entries['korilgan_h_var'] = tk.StringVar(window); entries['korilgan_m_var'] = tk.StringVar(window); entries['korilgan_s_var'] = tk.StringVar(window)
        
        tk.Label(frame, text="Vidio nomi:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['nomi'] = tk.Entry(frame, width=40); entries['nomi'].grid(row=r-1, column=1, columnspan=6, sticky="ew")
        
        tk.Label(frame, text="Umumiy vaqti:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['umumiy_h'] = tk.Spinbox(frame, from_=0, to=99, width=4, format="%02.0f", font=SPINBOX_FONT, textvariable=entries['umumiy_h_var'], command=update_time_limits); entries['umumiy_h'].grid(row=r-1, column=1, padx=(5,0))
        tk.Label(frame, text="H").grid(row=r-1, column=2); entries['umumiy_m'] = tk.Spinbox(frame, from_=0, to=59, width=4, format="%02.0f", font=SPINBOX_FONT, textvariable=entries['umumiy_m_var'], command=update_time_limits); entries['umumiy_m'].grid(row=r-1, column=3)
        tk.Label(frame, text="M").grid(row=r-1, column=4); entries['umumiy_s'] = tk.Spinbox(frame, from_=0, to=59, width=4, format="%02.0f", font=SPINBOX_FONT, textvariable=entries['umumiy_s_var'], command=update_time_limits); entries['umumiy_s'].grid(row=r-1, column=5)
        
        tk.Label(frame, text="Ko'rilgan vaqti:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['korilgan_h'] = tk.Spinbox(frame, from_=0, to=99, width=4, format="%02.0f", font=SPINBOX_FONT, textvariable=entries['korilgan_h_var'], command=update_time_limits); entries['korilgan_h'].grid(row=r-1, column=1, padx=(5,0))
        tk.Label(frame, text="H").grid(row=r-1, column=2); entries['korilgan_m'] = tk.Spinbox(frame, from_=0, to=59, width=4, format="%02.0f", font=SPINBOX_FONT, textvariable=entries['korilgan_m_var'], command=update_time_limits); entries['korilgan_m'].grid(row=r-1, column=3)
        tk.Label(frame, text="M").grid(row=r-1, column=4); entries['korilgan_s'] = tk.Spinbox(frame, from_=0, to=59, width=4, format="%02.0f", font=SPINBOX_FONT, textvariable=entries['korilgan_s_var'], command=update_time_limits); entries['korilgan_s'].grid(row=r-1, column=5)
        
        entries['umumiy_h_var'].trace_add("write", update_time_limits); entries['umumiy_m_var'].trace_add("write", update_time_limits); entries['umumiy_s_var'].trace_add("write", update_time_limits)
        entries['korilgan_h_var'].trace_add("write", update_time_limits); entries['korilgan_m_var'].trace_add("write", update_time_limits); entries['korilgan_s_var'].trace_add("write", update_time_limits)
        
        entries['umumiy_h_var'].set("00"); entries['umumiy_m_var'].set("00"); entries['umumiy_s_var'].set("00")
        entries['korilgan_h_var'].set("00"); entries['korilgan_m_var'].set("00"); entries['korilgan_s_var'].set("00")
        update_time_limits() 
        
        # --- Nollarni tozalashni bog'lash ---
        for entry in [entries['umumiy_h'], entries['umumiy_m'], entries['umumiy_s'], entries['korilgan_h'], entries['korilgan_m'], entries['korilgan_s']]:
            entry.bind('<FocusIn>', clear_on_focus)
            entry.bind('<FocusOut>', restore_zero_on_focusout)
            
        # --- Taymerdan vaqtni o'tkazish ---
        if timer_time_seconds is not None and timer_time_seconds > 0:
            h = timer_time_seconds // 3600
            m = (timer_time_seconds % 3600) // 60
            s = timer_time_seconds % 60
            
            # Agar 'Ko'rilgan vaqti' 00:00:00 bo'lsa, avtomatik kiritish
            if entries['korilgan_h_var'].get() == "00" and entries['korilgan_m_var'].get() == "00" and entries['korilgan_s_var'].get() == "00":
                entries['korilgan_h_var'].set(f"{h:02d}"); entries['korilgan_m_var'].set(f"{m:02d}"); entries['korilgan_s_var'].set(f"{s:02d}")
                update_time_limits()

        bt = "video"; window.geometry("550x" + str(230 + (row_num_start*30)))

    elif section_name == "🇷🇺 Rus tili o'rganish":
        
        def update_max_memorized_words(*args):
            try:
                total_words_str = entries['soni'].get().strip()
                total_words = int(total_words_str) if total_words_str.isdigit() else 0
                memorized_words_str = entries['yodlangan'].get().strip()
                current_memorized = int(memorized_words_str) if memorized_words_str.isdigit() else 0
                entries['yodlangan'].config(to=max(total_words, 0))
                if current_memorized > total_words:
                    entries['yodlangan'].delete(0, tk.END)
                    entries['yodlangan'].insert(0, str(total_words))
            except Exception:
                entries['yodlangan'].config(to=0)
        
        r = row_num_start
        total_words_var = tk.StringVar(window)
        
        tk.Label(frame, text="Mavzu:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['mavzu'] = tk.Entry(frame, width=40); entries['mavzu'].grid(row=r-1, column=1, sticky="ew")
        
        tk.Label(frame, text="So'zlar soni:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['soni'] = tk.Spinbox(frame, from_=0, to=9999, width=FIELD_WIDTH, font=SPINBOX_FONT, 
                                     textvariable=total_words_var, command=update_max_memorized_words)
        entries['soni'].grid(row=r-1, column=1, sticky="w")
        total_words_var.trace_add("write", update_max_memorized_words)
        
        tk.Label(frame, text="Yodlangan:").grid(row=r, column=0, sticky="w", padx=5, pady=5); r+=1
        entries['yodlangan'] = tk.Spinbox(frame, from_=0, to=9999, width=FIELD_WIDTH, font=SPINBOX_FONT)
        entries['yodlangan'].grid(row=r-1, column=1, sticky="w")
        
        total_words_var.set("0")
        entries['yodlangan'].delete(0, tk.END)
        entries['yodlangan'].insert(0, "0")
        update_max_memorized_words() 
        
        # --- Nollarni tozalashni bog'lash ---
        entries['soni'].bind('<FocusIn>', clear_on_focus)
        entries['soni'].bind('<FocusOut>', restore_zero_on_focusout)
        entries['yodlangan'].bind('<FocusIn>', clear_on_focus)
        entries['yodlangan'].bind('<FocusOut>', restore_zero_on_focusout)

        bt = "russian"; window.geometry("550x" + str(200 + (row_num_start*30)))

    elif section_name == "💪 Jismoniy mashqlar":
        
        last_data = read_physical_data_from_word(); row = row_num_start
        
        def add_row(lbl, k, n, r):
            tk.Label(frame, text=lbl).grid(row=r, column=0, sticky="w", padx=5, pady=5)
            entries[k] = tk.Spinbox(frame, from_=0, to=99999, width=FIELD_WIDTH, font=SPINBOX_FONT); entries[k].grid(row=r, column=1, sticky="w", pady=5)
            tk.Label(frame, text=f"(Norma: {n})", fg="blue").grid(row=r, column=2, padx=10, pady=5)
            lv = last_data.get(k, 0)
            if lv > 0:
                pc = round((lv/n)*100) if n>0 else 0
                tk.Label(frame, text=f"Oldingi natija: {lv} ({pc}%)", fg="green" if pc>=100 else "red").grid(row=r+1, column=0, columnspan=3, sticky="w", padx=5, pady=(0,10))
                return 2
            return 1
            
        row += add_row("Yelka mashqi:", 'yelka', NORMS['yelka'], row)
        row += add_row("Kuch mashqi:", 'kuch', NORMS['kuch'], row)
        row += add_row("Bilak mashqi:", 'bilak', NORMS['bilak'], row)
        
        # --- Nollarni tozalashni bog'lash ---
        for key in ['yelka', 'kuch', 'bilak']:
            entries[key].bind('<FocusIn>', clear_on_focus)
            entries[key].bind('<FocusOut>', restore_zero_on_focusout)
            
        bt = "physical"; window.geometry("550x" + str(300 + (row_num_start*30)))

    elif section_name == "🕌 Sura yodlash":
        prev_sura_data = read_previous_sura_data()
        
        def update_max_memorized_ayat(*args):
            try:
                if 'oyat_soni' not in entries: return
                total_ayat_str = entries['oyat_soni'].get().strip()
                total_ayat = int(total_ayat_str) if total_ayat_str.isdigit() else 0
                memorized_ayat_str = entries['yodlangan_oyat'].get().strip()
                current_memorized = int(memorized_ayat_str) if memorized_ayat_str.isdigit() else 0
                entries['yodlangan_oyat'].config(to=max(total_ayat, 0))
                if current_memorized > total_ayat:
                    entries['yodlangan_oyat'].delete(0, tk.END)
                    entries['yodlangan_oyat'].insert(0, str(total_ayat))
            except Exception:
                entries['yodlangan_oyat'].config(to=0)

        r = row_num_start
        total_ayat_var = tk.StringVar(window)
        
        tk.Label(frame, text="Sura nomi:").grid(row=r, column=0, sticky="w", padx=5); r+=1
        entries['sura_nomi'] = tk.Entry(frame, width=40); entries['sura_nomi'].grid(row=r-1, column=1, sticky="ew")
        
        tk.Label(frame, text="Oyatlar soni:").grid(row=r, column=0, sticky="w", padx=5); r+=1
        entries['oyat_soni'] = tk.Spinbox(frame, from_=0, to=999, width=FIELD_WIDTH, font=SPINBOX_FONT, 
                                          textvariable=total_ayat_var, command=update_max_memorized_ayat)
        entries['oyat_soni'].grid(row=r-1, column=1, sticky="w")
        total_ayat_var.trace_add("write", update_max_memorized_ayat)
        
        tk.Label(frame, text="Yodlangan:").grid(row=r, column=0, sticky="w", padx=5); r+=1
        entries['yodlangan_oyat'] = tk.Spinbox(frame, from_=0, to=999, width=FIELD_WIDTH, font=SPINBOX_FONT)
        entries['yodlangan_oyat'].grid(row=r-1, column=1, sticky="w")
        
        if prev_sura_data['sura_nomi']:
             entries['sura_nomi'].insert(0, prev_sura_data['sura_nomi'])
             total_ayat_var.set(str(prev_sura_data['oyat_soni']))
             entries['yodlangan_oyat'].delete(0, tk.END)
             entries['yodlangan_oyat'].insert(0, str(prev_sura_data['yodlangan_oyat']))
        else:
             total_ayat_var.set("0")
             entries['yodlangan_oyat'].delete(0, tk.END)
             entries['yodlangan_oyat'].insert(0, "0")
                  
        update_max_memorized_ayat() 
        
        # --- Nollarni tozalashni bog'lash ---
        entries['oyat_soni'].bind('<FocusIn>', clear_on_focus)
        entries['oyat_soni'].bind('<FocusOut>', restore_zero_on_focusout)
        entries['yodlangan_oyat'].bind('<FocusIn>', clear_on_focus)
        entries['yodlangan_oyat'].bind('<FocusOut>', restore_zero_on_focusout)
                  
        bt = "sura"; window.geometry("550x" + str(200 + (row_num_start*30))) 

    tk.Button(window, text="Saqlash", command=lambda: save_data_to_word(bt, entries, window), bg="#1E88E5", fg="white", font=("Arial", 12, "bold")).pack(pady=15)
    window.transient(start_menu)


# --- ASOSIY OYNA ---
# Global obyektni shu yerda yaratamiz
start_menu = tk.Tk()
start_menu.title("Kunlik Hisobot")
start_menu.geometry("420x550")
start_menu.resizable(False, False)

tk.Label(start_menu, text=f"Sana: {date.today().strftime('%d.%m.%Y')}", font=("Arial", 14, "bold"), fg="darkgreen").pack(pady=(15, 5))

all_sections = ["📚 Kitob o'qish", "💡 Manaviy vaqt", "🇷🇺 Rus tili o'rganish", "💪 Jismoniy mashqlar", "🕌 Sura yodlash"]

for s in all_sections:
    row = tk.Frame(start_menu)
    row.pack(pady=5)
    
    # create_section_window endi aniqlangan (defined)
    btn = tk.Button(row, text=s, command=lambda x=s: create_section_window(x), width=30, height=2, font=("Arial", 10), bg="#F0F0F0")
    btn.pack(side=tk.LEFT)
    section_buttons[s] = btn
    
    lbl = tk.Label(row, text="", font=("Arial", 14), fg="green", width=3)
    lbl.pack(side=tk.LEFT, padx=5)
    section_status_labels[s] = lbl

update_menu_checkmarks()

# --- Taymerni ochish tugmasi ---
tk.Label(start_menu, text="--------------------------", fg="grey").pack(pady=(10, 5))

tk.Button(start_menu, text="⏱ Taymerni ochish", command=create_timer_window, 
          width=30, height=1, bg="#FFEB3B", fg="black", font=("Arial", 10, "bold")).pack(pady=5)

# --- Hisobot va Boshqaruv tugmalari ---
tk.Label(start_menu, text="--------------------------", fg="grey").pack(pady=(10, 5))

tk.Button(start_menu, text="📈 Hisobotni Ko'rish", command=show_report_window, width=30, height=1, bg="#B3E5FC", fg="#0288D1", font=("Arial", 10, "bold")).pack(pady=5)

tk.Button(start_menu, text="🗑 Bugungi faylni o'chirish", command=delete_todays_file, width=30, height=1, bg="#FFCDD2", fg="red", font=("Arial", 10, "bold")).pack(pady=5)


start_menu.mainloop()