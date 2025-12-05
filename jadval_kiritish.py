import tkinter as tk
from tkinter import messagebox
from tkinter import ttk 
from tkinter.filedialog import asksaveasfilename
import csv
from datetime import datetime, date, timedelta

class JadvalKiritingApp:
    def __init__(self, master):
        self.master = master
        master.title("✍️ Jadval (Tayyor? ✅ Bajarildi belgisi bilan)")
        
        # Ustunlar tartibi
        self.ustunlar = ["№", "Jadval", "Nomi", "Norma", "Bajarildi", "Qoldi", "Qolgan Kun", "Tayyor?"] 
        self.malumotlar = []
        self.nomer = 1
        
        # Talab bo'yicha ✅ Unicode belgisi
        self.CHECKED_MARK = "✅" 
        self.UNCHECKED_MARK = "" 
        
        self._active_editor = None 
        
        self.create_table_view()
        self.create_controls()

        self.load_initial_data() 
        self.update_remaining_time() 

    def create_table_view(self):
        """Ma'lumotlar ro'yxatini va tahrirlash imkoniyatini yaratadi (Chiziqlar bilan)."""
        
        table_frame = tk.Frame(self.master, padx=10, pady=5)
        table_frame.pack(fill='both', expand=True)
        
        # --- TREEVIEW STILINI SOZLASH ---
        style = ttk.Style()
        style.theme_use("clam") 
        style.configure("Treeview", fieldbackground="white", rowheight=25, bordercolor="#aaa", borderwidth=1, relief="solid")
        style.configure("Treeview.Heading", background="#e0e0e0", bordercolor="#aaa", borderwidth=1, relief="raised")
        style.layout("Treeview", [('Treeview.treearea', {'sticky': 'nswe'})]) 
        # --- STIL SOZLASH TUGADI ---
        
        self.tree = ttk.Treeview(table_frame, columns=self.ustunlar, show='headings')
        
        for col in self.ustunlar:
            self.tree.heading(col, text=col)
            if col == "Qolgan Kun":
                 self.tree.column(col, width=150, anchor=tk.CENTER)
            elif col == "Tayyor?": 
                 # ✅ belgisini to'g'ri ko'rsatish uchun shrift kattaligini oshirish kerak bo'lishi mumkin
                 self.tree.column(col, width=60, anchor=tk.CENTER)
            elif col in ["Jadval", "Nomi"]:
                 self.tree.column(col, width=100, anchor=tk.W)
            else:
                 self.tree.column(col, width=80, anchor=tk.CENTER)
        
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        
        vsb.pack(side='right', fill='y')
        hsb.pack(side='bottom', fill='x')
        self.tree.pack(fill='both', expand=True)
        
        self.tree.bind('<Button-1>', self.on_single_click) 

    def load_initial_data(self):
        """Dastlabki ma'lumotlarni yuklaydi (8 ustunli)."""
        
        # Tayyor? holati: 0 - bajarilmagan, 1 - bajarilgan
        dastlabki_malumotlar = [
            ["1", "ishlab", "chiqarish", "100", "50", "50", "", "0"], 
            ["2", "asosiy", "tili", "10", "3", "7", "", "1"],         
            ["3", "", "Massa", "", "", "", "", "0"],              
        ]
        
        for row in dastlabki_malumotlar:
            if len(row) < len(self.ustunlar):
                row.extend([''] * (len(self.ustunlar) - len(row)))
                
            item_id = row[0]
            values_to_insert = row[:len(self.ustunlar)]
            
            self.tree.insert('', tk.END, values=values_to_insert, iid=item_id) 
            
            # Matn belgisini o'rnatish
            self.set_checkbox_mark(item_id, values_to_insert[self.ustunlar.index("Tayyor?")])
            
        self.nomer = len(dastlabki_malumotlar) + 1 
        self.update_malumotlar_list()

    def set_checkbox_mark(self, item_id, state):
        """Tayyor? ustuniga ✅ yoki bo'sh joy belgisini o'rnatadi."""
        
        tayyor_index = self.ustunlar.index("Tayyor?")
        
        mark = self.CHECKED_MARK if str(state) == "1" else self.UNCHECKED_MARK
        
        # Vizual ustunni yangilash (✅ ni ko'rsatish)
        self.tree.set(item_id, "Tayyor?", mark)
        
        # Ikkilamchi (yashirin) qiymatlar ro'yxatidagi raqamli holatni yangilash
        current_values = list(self.tree.item(item_id, 'values'))
        current_values[tayyor_index] = str(state)
        self.tree.item(item_id, values=current_values)


    def toggle_checkbox(self, item_id):
        """Tayyor? holatini o'zgartiradi (0 <-> 1)."""
        
        values = list(self.tree.item(item_id, 'values'))
        tayyor_index = self.ustunlar.index("Tayyor?")
        
        current_state = values[tayyor_index]
        new_state = "0" if str(current_state) == "1" else "1"
        
        # Matn belgisini yangilash
        self.set_checkbox_mark(item_id, new_state)
        
        # Qiymatlar ro'yxatini saqlash
        values[tayyor_index] = new_state
        self.tree.item(item_id, values=values)
        
        self.update_malumotlar_list() 
    
    # --- update_remaining_time (o'zgarishsiz qoladi) ---

    def update_remaining_time(self):
        hozirgi_vaqt = datetime.now()
        kun_yakuni = datetime.combine(hozirgi_vaqt.date(), datetime.max.time())
        
        for item_id in self.tree.get_children():
            values = list(self.tree.item(item_id, 'values'))
            qolgan_vaqt_str = ""
            delta = kun_yakuni - hozirgi_vaqt
            total_seconds = delta.total_seconds()
            qolgan_kun_index = self.ustunlar.index("Qolgan Kun")
            
            if total_seconds > 0:
                hours = int(total_seconds // 3600)
                minutes = int((total_seconds % 3600) // 60)
                seconds = int(total_seconds % 60)
                qolgan_vaqt_str = f"{hours:02}:{minutes:02}:{seconds:02} qoldi"
            else:
                qolgan_vaqt_str = "Yangi Kun!"
                
            if len(values) <= qolgan_kun_index:
                 values.extend([''] * (qolgan_kun_index + 1 - len(values)))
                 
            if values[qolgan_kun_index] != qolgan_vaqt_str:
                 values[qolgan_kun_index] = qolgan_vaqt_str
                 self.tree.item(item_id, values=values)
                 
        self.master.after(1000, self.update_remaining_time)
        self.update_malumotlar_list()
    
    def on_single_click(self, event):
        item_id = self.tree.identify_row(event.y)
        column = self.tree.identify_column(event.x)
        
        if not item_id: return
        
        column_index = int(column.replace('#', '')) - 1 
        column_name = self.ustunlar[column_index] 
        
        if column_name == "Tayyor?":
            self.toggle_checkbox(item_id)
            return
            
        if column_name in ["№", "Qoldi", "Qolgan Kun"]: return
            
        if self._active_editor and self._active_editor.winfo_exists():
            try: self._active_editor.focus_out() 
            except Exception: self._active_editor.destroy()
            
        x, y, width, height = self.tree.bbox(item_id, column)
        current_value = self.tree.set(item_id, column)

        
        def save_edit(event):
            new_value = self._active_editor.get().strip() 
            is_valid = True
            
            if column_name in ["Norma", "Bajarildi"]:
                 if new_value and not (new_value.isdigit() and int(new_value) >= 0):
                    messagebox.showerror("Xato", f"'{column_name}' ustuniga faqat butun son kiritilishi kerak.")
                    is_valid = False
            
            if is_valid:
                self.tree.set(item_id, column, new_value)
                
                norma_val = self.tree.set(item_id, "Norma")
                bajarildi_val = self.tree.set(item_id, "Bajarildi")
                
                try:
                    norma_int = int(norma_val) if norma_val else 0
                    bajarildi_int = int(bajarildi_val) if bajarildi_val else 0
                    qoldi_hisoblash = str(norma_int - bajarildi_int)
                except ValueError:
                    qoldi_hisoblash = "" 

                self.tree.set(item_id, "Qoldi", qoldi_hisoblash)
                
                self.update_malumotlar_list() 
            else:
                 self.tree.set(item_id, column, current_value)

            if self._active_editor and self._active_editor.winfo_exists():
                self._active_editor.destroy()
                self._active_editor = None


        if column_name in ["Norma", "Bajarildi"]:
            editor_widget = ttk.Spinbox(self.master, from_=0, to=9999999, increment=1, wrap=True, width=int(width/6.5))
        else:
            editor_widget = ttk.Entry(self.master, width=int(width/6.5))

        self._active_editor = editor_widget 

        editor_widget.place(x=x + self.tree.winfo_x(), y=y + self.tree.winfo_y(), width=width, height=height, anchor='nw')
        editor_widget.insert(0, current_value)
        editor_widget.focus()
        
        editor_widget.bind('<Return>', save_edit) 
        editor_widget.bind('<FocusOut>', save_edit) 
    
    # --- Qolgan funksiyalar (o'zgarishsiz qoladi) ---

    def update_malumotlar_list(self):
        self.malumotlar = []
        for child_id in self.tree.get_children():
            self.malumotlar.append(list(self.tree.item(child_id, 'values')))

    def add_empty_row(self):
        new_nomer = str(self.nomer)
        empty_row = [new_nomer] + [''] * (len(self.ustunlar) - 2) + ["0"] 
        
        new_item_id = self.tree.insert('', tk.END, values=empty_row, iid=new_nomer) 
        self.set_checkbox_mark(new_item_id, "0") 
        self.nomer += 1
        
        self.tree.selection_set(new_item_id)
        self.tree.focus(new_item_id)
        self.update_malumotlar_list()
        
    def delete_selected_rows(self):
        selected_items = self.tree.selection()
        
        if not selected_items:
            messagebox.showwarning("Ogohlantirish", "Iltimos, o'chirish uchun avval biror qatorni tanlang.")
            return

        if messagebox.askyesno("Tasdiqlash", f"Haqiqatan ham {len(selected_items)} ta qatorni o'chirmoqchimisiz?"):
            for item_id in selected_items:
                self.tree.delete(item_id)
            
            self.renumber_rows() 
            messagebox.showinfo("O'chirildi", f"{len(selected_items)} ta qator muvaffaqiyatli o'chirildi.")

    def renumber_rows(self):
        all_data = []
        for child_id in self.tree.get_children():
             all_data.append(list(self.tree.item(child_id, 'values')))
             
        self.tree.delete(*self.tree.get_children())
        
        current_nomer = 1
        
        for row_data in all_data:
            if row_data:
                row_data[0] = str(current_nomer) 
                
                if len(row_data) < len(self.ustunlar):
                     row_data.extend([''] * (len(self.ustunlar) - len(row_data)))
                     
                item_id = str(current_nomer)
                values_to_insert = row_data[:len(self.ustunlar)]
                self.tree.insert('', tk.END, values=values_to_insert, iid=item_id)
                
                # Qayta joylashda ✅ belgisini qayta o'rnatish
                self.set_checkbox_mark(item_id, values_to_insert[self.ustunlar.index("Tayyor?")]) 
                current_nomer += 1
                
        self.nomer = current_nomer
        self.update_malumotlar_list()
    
    def create_controls(self):
        control_frame = tk.Frame(self.master, padx=10, pady=10, bg='#f0f0f0', relief='ridge', bd=2) 
        control_frame.pack(fill='x')
        
        add_button = tk.Button(control_frame, text="➕ Yangi qator qo'shish", command=self.add_empty_row, bg='#4CAF50', fg='white', relief=tk.RAISED, padx=10)
        add_button.pack(side=tk.LEFT, padx=5, pady=5)

        delete_button = tk.Button(control_frame, text="➖ Qatorni o'chirish", command=self.delete_selected_rows, bg='#F44336', fg='white', relief=tk.RAISED, padx=10)
        delete_button.pack(side=tk.LEFT, padx=5, pady=5)
        
        save_button = tk.Button(control_frame, text="💾 Ma'lumotlarni saqlash (CSV)", command=self.save_data, bg='#2196F3', fg='white', relief=tk.RAISED, padx=10)
        save_button.pack(side=tk.LEFT, padx=5, pady=5)

    def save_data(self):
        file_path = asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV fayllar", "*.csv"), ("Barcha fayllar", "*.*")],
            title="Ma'lumotlarni CSV formatida saqlash"
        )

        if file_path:
            try:
                final_data = []
                for child_id in self.tree.get_children():
                    final_data.append(self.tree.item(child_id, 'values'))
                    
                with open(file_path, 'w', newline='', encoding='utf-8') as f:
                    writer = csv.writer(f)
                    writer.writerow(self.ustunlar)
                    writer.writerows(final_data)
                messagebox.showinfo("Saqlandi", f"Ma'lumotlar muvaffaqiyatli saqlandi:\n{file_path}")
            except Exception as e:
                messagebox.showerror("Xato", f"Faylni saqlashda xato yuz berdi:\n{e}")


if __name__ == '__main__':
    root = tk.Tk()
    app = JadvalKiritingApp(root)
    root.mainloop()