import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import sys
import threading
import pandas as pd
import xlwt
from datetime import datetime
import os

def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("PyStoricoITZ by SISTINA ver. 1.2 Beta")
        self.root.geometry("650x350")
        self.root.resizable(False, False)
        
        # Color configuration
        self.bg_color = '#003E89'
        self.root.configure(bg=self.bg_color)
        
        # Styling
        self.style = ttk.Style()
        self.style.configure("TFrame", background=self.bg_color)
        self.style.configure("TLabel", background=self.bg_color, foreground="white")
        # Combobox styling is limited, but we can try to make the background match
        self.style.configure("TCombobox", fieldbackground="white", background=self.bg_color)
        
        # Custom style for Esci button
        self.style.configure("Red.TButton", foreground="#FC0012")

        # Set application icon

        try:
            self.root.iconbitmap(resource_path(r'icon/tim.ico'))
        except Exception as e:
            print(f"Impossibile caricare l'icona: {e}")


        # Main frame with padding
        self.main_frame = ttk.Frame(self.root, padding="20")
        self.main_frame.pack(fill=tk.BOTH, expand=True)

        # Label
        self.label = ttk.Label(self.main_frame, text="Tipo di Listino:")
        self.label.grid(row=0, column=0, padx=5, pady=10, sticky=tk.W)

        # Combobox
        self.listino_var = tk.StringVar()
        self.combo = ttk.Combobox(self.main_frame, textvariable=self.listino_var, state="readonly")
        self.combo['values'] = ("Listino STD", "Listino ECHO", "Listino TERM")
        self.combo.grid(row=0, column=1, padx=5, pady=10, sticky=tk.EW)
        # We remove self.combo.current(0) so the user has to make a selection to activate buttons
        # Or we can keep it and just not activate them until the event fires
        self.combo.bind("<<ComboboxSelected>>", self.on_listino_select)

        # Row 1: File Listino
        self.label_file = ttk.Label(self.main_frame, text="File Listino:")
        self.label_file.grid(row=1, column=0, padx=5, pady=10, sticky=tk.W)

        self.file_path_var = tk.StringVar()
        self.entry_file = ttk.Entry(self.main_frame, textvariable=self.file_path_var, state="readonly")
        self.entry_file.grid(row=1, column=1, padx=5, pady=10, sticky=tk.EW)

        self.btn_select = ttk.Button(self.main_frame, text="Seleziona Listino", command=self.seleziona_file, state="disabled")
        self.btn_select.grid(row=1, column=2, padx=5, pady=10)

        # Row 2: File Storico
        self.label_storico = ttk.Label(self.main_frame, text="File Storico:")
        self.label_storico.grid(row=2, column=0, padx=5, pady=10, sticky=tk.W)

        self.storico_path_var = tk.StringVar()
        self.entry_storico = ttk.Entry(self.main_frame, textvariable=self.storico_path_var, state="readonly")
        self.entry_storico.grid(row=2, column=1, padx=5, pady=10, sticky=tk.EW)

        self.btn_select_storico = ttk.Button(self.main_frame, text="Seleziona Storico", command=self.seleziona_storico, state="disabled")
        self.btn_select_storico.grid(row=2, column=2, padx=5, pady=10)

        # Configure column weight for main inputs to expand
        self.main_frame.columnconfigure(1, weight=1)

        # Button Frame (for bottom buttons)
        self.button_frame = ttk.Frame(self.main_frame)
        self.button_frame.grid(row=4, column=0, columnspan=3, pady=(40, 0), sticky=tk.EW)
        
        # Configure button frame columns
        self.button_frame.columnconfigure(0, weight=1) # Left spacer
        self.button_frame.columnconfigure(1, weight=0) # Center button
        self.button_frame.columnconfigure(2, weight=1) # Right spacer / alignment

        # Elabora Button (Center)
        self.btn_elabora = ttk.Button(self.button_frame, text="Elabora", command=self.elabora, state="disabled")
        self.btn_elabora.grid(row=0, column=1, pady=(0, 20))

        # Esci Button (Bottom Right)
        # Using ttk.Button with custom style for red text
        self.btn_esci = ttk.Button(
            self.main_frame, 
            text="Esci", 
            command=self.esci,
            style="Red.TButton"
        )
        # Placing it directly in main_frame at the bottom right with padding
        self.btn_esci.grid(row=6, column=2, sticky=tk.SE, padx=10, pady=10)

    def show_spinner(self):
        self.spinner = tk.Toplevel(self.root)
        self.spinner.title("Elaborazione")
        self.spinner.geometry("300x120")
        self.spinner.resizable(False, False)
        self.spinner.configure(bg=self.bg_color)
        self.spinner.transient(self.root)
        self.spinner.grab_set()

        try:
            self.spinner.iconbitmap(resource_path(r'icon/tim.ico'))
        except Exception as e:
            print(f"Impossibile caricare l'icona nella popup: {e}")
        
        # Center the spinner relative to the root
        x = self.root.winfo_x() + (self.root.winfo_width() // 2) - 150
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - 60
        self.spinner.geometry(f"+{x}+{y}")

        lbl = ttk.Label(self.spinner, text="Attendere, elaborazione in corso...", padding=10)
        lbl.pack()

        self.progress = ttk.Progressbar(self.spinner, mode='indeterminate', length=200)
        self.progress.pack(pady=10)
        self.progress.start()
        
        self.root.update()

    def hide_spinner(self):
        if hasattr(self, 'spinner'):
            self.progress.stop()
            self.spinner.grab_release()
            self.spinner.destroy()

    def on_listino_select(self, event):
        if self.listino_var.get():
            self.btn_select.config(state="normal")
            self.btn_select_storico.config(state="normal")
            self.check_files()

    def check_files(self):
        if self.file_path_var.get() and self.storico_path_var.get():
            self.btn_elabora.config(state="normal")
        else:
            self.btn_elabora.config(state="disabled")

    def seleziona_file(self):
        filename = filedialog.askopenfilename(
            title="Seleziona il file listino",
            filetypes=(("File Excel", "*.xls *.XLS"), ("Tutti i file", "*.*"))
        )
        if filename:
            self.file_path_var.set(filename)
            self.check_files()

    def seleziona_storico(self):
        filename = filedialog.askopenfilename(
            title="Seleziona il file storico",
            filetypes=(("File CSV", "*.csv *.CSV"), ("Tutti i file", "*.*"))
        )
        if filename:
            self.storico_path_var.set(filename)
            self.check_files()

    def elabora(self):
        # Disable button to prevent double clicks
        self.btn_elabora.config(state="disabled")
        self.show_spinner()
        
        # Start processing in a separate thread
        thread = threading.Thread(target=self.run_processing)
        thread.start()

    def run_processing(self):
        try:
            listino_path = self.file_path_var.get()
            storico_path = self.storico_path_var.get()
            tipo_listino = self.listino_var.get()

            # 1. Read Listino
            try:
                # Using pandas with xlrd for .xls
                df_listino = pd.read_excel(listino_path, engine='xlrd')
            except Exception as e:
                err_msg = f"Errore apertura listino: {e}"
                self.root.after(0, lambda: messagebox.showerror("Errore", err_msg))
                return

            expected_cols = [
                'Destination', 'Country Code', 'Rate Eco', 'Rate Peck', 
                'Effective Start Date', 'Effective End Date', 
                'Livello Tariffario', 'Tipologia di Valorizzazione'
            ]
            
            # Check if all expected columns are present
            if not all(col in df_listino.columns for col in expected_cols):
                self.root.after(0, lambda: messagebox.showerror("Errore Struttura", "Il file listino non ha la struttura richiesta (almeno 8 colonne specifiche)."))
                return

            # 2. Load Storico in memory for performance
            try:
                # Prova diverse codifiche per gestire file generati da diversi sistemi (es. Excel su Windows)
                encodings = ['utf-8', 'latin-1', 'cp1252']
                df_storico = None
                last_err = None
                import csv
                
                for enc in encodings:
                    try:
                        valid_rows = []
                        with open(storico_path, 'r', encoding=enc) as f:
                            reader = csv.reader(f, delimiter=';')
                            for row in reader:
                                # Salta le righe prima dell'header che non hanno 10 colonne
                                if len(row) == 10:
                                    valid_rows.append(row)
                        
                        if valid_rows:
                            df_storico = pd.DataFrame(valid_rows, dtype=str)
                            break # Se carica correttamente, esce dal ciclo
                        else:
                            last_err = Exception(f"Nessuna riga con 10 colonne trovata con codifica {enc}.")
                            continue
                    except Exception as e:
                        last_err = e
                        continue
                
                if df_storico is None:
                    raise last_err if last_err else Exception("Impossibile decodificare il file storico o nessuna riga valida trovata.")

                # Store in dict for O(1) lookup: key is column index 1 (Country Code)
                storico_dict = {}
                for _, row in df_storico.iterrows():
                    cc = str(row[1])
                    if cc not in storico_dict:
                        storico_dict[cc] = []
                    
                    # Normalizzazione data storico (DD/MM/YYYY) per il confronto
                    row_list = row.tolist()
                    try:
                        norm_date = datetime.strptime(str(row[4]), '%d/%m/%Y').date()
                    except:
                        norm_date = str(row[4])
                    
                    storico_dict[cc].append({'data': row_list, 'norm_date': norm_date})
            except Exception as e:
                err_msg = f"Errore caricamento storico: {e}"
                self.root.after(0, lambda: messagebox.showerror("Errore", err_msg))
                return

            all_results = []
            
            # 3. Process Listino rows
            for _, l_row in df_listino.iterrows():
                country_code = str(l_row['Country Code'])
                # Apply transformation
                if not country_code.startswith("00"):
                    country_code = "00" + country_code
                
                if tipo_listino == "Listino ECHO":
                    country_code = "S" + country_code
                elif tipo_listino == "Listino TERM":
                    country_code = "T" + country_code

                # Normalizzazione data listino per il confronto (una volta per riga)
                try:
                    l_norm_date = pd.to_datetime(l_row['Effective Start Date']).date()
                except:
                    l_norm_date = str(l_row['Effective Start Date'])

                end_date_val = l_row['Effective End Date']
                if pd.isna(end_date_val) or str(end_date_val).strip() == '' or str(end_date_val).strip().lower() == 'nat':
                    is_deactivation = False
                else:
                    is_deactivation = True

                # Search in storico
                found_match = False
                matched_s_row = None
                first_s_row = None

                if country_code in storico_dict:
                    first_s_row = storico_dict[country_code][0]['data']
                    for s_info in storico_dict[country_code]:
                        s_row = s_info['data']
                        s_norm_date = s_info['norm_date']

                        # Match components
                        match_dest = str(l_row['Destination']) == str(s_row[0])
                        match_livello = str(l_row['Livello Tariffario']) == str(s_row[6])
                        match_rate_eco = str(l_row['Rate Eco']) == str(s_row[2])
                        match_rate_peck = str(l_row['Rate Peck']) == str(s_row[3])
                        
                        # Confronto date normalizzate (solo parte data)
                        match_start = l_norm_date == s_norm_date
                        
                        if match_dest and match_livello and match_rate_eco and match_rate_peck and match_start:
                            found_match = True
                            matched_s_row = s_row
                            break
                            
                # Control logic
                controls_ok = False
                storico_out = [''] * len(df_storico.columns)
                note_out = ''
                
                if is_deactivation:
                    if found_match:
                        controls_ok = True
                        note_out = 'OK'
                    else:
                        controls_ok = False
                        if first_s_row:
                            storico_out = first_s_row
                            # Trova le differenze rispetto alla prima riga dello storico
                            diffs = []
                            if str(l_row['Destination']) != str(first_s_row[0]): diffs.append("Destination")
                            if str(l_row['Livello Tariffario']) != str(first_s_row[6]): diffs.append("Livello Tariffario")
                            if str(l_row['Rate Eco']) != str(first_s_row[2]): diffs.append("Rate Eco")
                            if str(l_row['Rate Peck']) != str(first_s_row[3]): diffs.append("Rate Peck")
                            
                            s_first_norm_date = storico_dict[country_code][0]['norm_date']
                            if l_norm_date != s_first_norm_date: diffs.append("Effective Start Date")
                            
                            note_out = "Differenze: " + ", ".join(diffs) if diffs else "Nessuna corrispondenza esatta trovata"
                        else:
                            note_out = 'Country Code non presente nello storico'
                else:
                    # Activation
                    if not found_match:
                        controls_ok = True
                        note_out = 'OK'
                    else:
                        controls_ok = False
                        storico_out = matched_s_row
                        note_out = 'Errore: occorrenza già presente nello storico'

                all_results.append(l_row.tolist() + storico_out + [note_out])

            # 4. Generate Output
            fail_count = sum(1 for row in all_results if row[-1] != 'OK')
            out_filename = None
            if len(all_results) > 0:
                out_filename = f"CheckListino_{datetime.now().strftime('%Y%m%d%H%M')}.xls"
                wb = xlwt.Workbook()
                ws = wb.add_sheet('Esito')
                
                # Write Header (Listino cols + Storico cols + Note)
                header = df_listino.columns.tolist() + [f"Storico_Col_{i+1}" for i in range(len(df_storico.columns))] + ["Note"]
                for col_idx, val in enumerate(header):
                    ws.write(0, col_idx, str(val))
                
                # Write Data
                for row_idx, row_data in enumerate(all_results):
                    for col_idx, val in enumerate(row_data):
                        if pd.isna(val):
                            str_val = ""
                        else:
                            str_val = str(val)
                            if str_val.lower() in ['nan', 'nat']:
                                str_val = ""
                        ws.write(row_idx + 1, col_idx, str_val)
                
                wb.save(out_filename)
            
            # Show completion popup
            self.root.after(0, lambda: self.finish_processing(fail_count, out_filename))

        except Exception as e:
            err_msg = f"Si è verificato un errore: {e}"
            self.root.after(0, lambda: messagebox.showerror("Errore Critico", err_msg))
        finally:
            self.root.after(0, self.hide_spinner)
            self.root.after(0, lambda: self.btn_elabora.config(state="normal"))

    def finish_processing(self, count, filename=None):
        msg = f"Elaborazione terminata.\nTotale differenze trovate: {count}"
        if filename:
            msg += f"\n\nGenerato file {filename}"
        
        # Popup personalizzata con lo stesso sfondo della pagina principale
        popup = tk.Toplevel(self.root)
        popup.title("Elaborazione Completata")
        popup.geometry("450x200")
        popup.resizable(False, False)
        popup.configure(bg=self.bg_color)
        popup.transient(self.root)
        popup.grab_set()

        try:
            popup.iconbitmap(resource_path(r'icon/tim.ico'))
        except:
            pass

        # Centro la popup
        x = self.root.winfo_x() + (self.root.winfo_width() // 2) - 225
        y = self.root.winfo_y() + (self.root.winfo_height() // 2) - 100
        popup.geometry(f"+{x}+{y}")

        # Testo in bianco
        lbl = tk.Label(
            popup, 
            text=msg, 
            bg=self.bg_color, 
            fg="white", 
            font=("Arial", 11), 
            justify=tk.CENTER,
            padx=20,
            pady=20
        )
        lbl.pack(expand=True, fill=tk.BOTH)

        # Pulsante OK
        btn_ok = ttk.Button(popup, text="OK", command=popup.destroy)
        btn_ok.pack(pady=(0, 20))

    def esci(self):
        self.root.destroy()
        sys.exit()

if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
