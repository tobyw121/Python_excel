import os
import shutil
import tempfile
import datetime
import tkinter as tk
from tkinter import messagebox, filedialog

def get_recovery_folder():
    """Erstellt den Zielordner auf dem Desktop."""
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    recovery_dir = os.path.join(desktop, "Gerettete_Excel_Dateien")
    if not os.path.exists(recovery_dir):
        os.makedirs(recovery_dir)
    return recovery_dir

def browse_folder():
    """Öffnet einen Dialog zur Auswahl des Netzlaufwerks/Ordners."""
    folder_selected = filedialog.askdirectory(title="Netzlaufwerk oder Ordner auswählen")
    if folder_selected:
        entry_custom_path.config(state=tk.NORMAL)
        entry_custom_path.delete(0, tk.END)
        entry_custom_path.insert(0, folder_selected)
        entry_custom_path.config(state="readonly")
        radio_custom.select()

def scan_files():
    """Sucht nach temporären und gesicherten Excel-Dateien je nach Modus."""
    listbox.delete(0, tk.END)
    global current_found_files
    current_found_files = []
    
    mode = search_mode.get()
    recursive = False
    
    # 1. Ziel-Ordner und Dateiendungen ermitteln
    if mode == "temp":
        target_dir = tempfile.gettempdir()
        valid_ext = ('.tmp',)
    elif mode == "autorecover":
        # Versteckter AppData Ordner für Excel-Sicherungen
        target_dir = os.path.join(os.getenv('APPDATA'), 'Microsoft', 'Excel')
        valid_ext = ('.xlsb', '.asd', '.xls', '.xlsx')
        recursive = True # Hier gibt es Unterordner!
    elif mode == "unsaved":
        # Versteckter LocalAppData Ordner für nicht gespeicherte Dateien
        target_dir = os.path.join(os.getenv('LOCALAPPDATA'), 'Microsoft', 'Office', 'UnsavedFiles')
        valid_ext = ('.xlsb', '.asd', '.xls')
    else:
        target_dir = entry_custom_path.get()
        valid_ext = ('.tmp', '.bak')
        if not target_dir or not os.path.exists(target_dir):
            messagebox.showerror("Fehler", "Bitte wähle zuerst einen gültigen Ordner aus.")
            return

    if not os.path.exists(target_dir):
        messagebox.showinfo("Info", f"Der Ordner existiert auf diesem PC nicht:\n{target_dir}\n(Vielleicht wurde Excel hier noch nie genutzt?)")
        return

    # 2. Datum und Uhrzeit prüfen
    try:
        date_str = entry_date.get()
        start_str = entry_start.get()
        end_str = entry_end.get()
        
        start_dt = datetime.datetime.strptime(f"{date_str} {start_str}", "%d.%m.%Y %H:%M")
        end_dt = datetime.datetime.strptime(f"{date_str} {end_str}", "%d.%m.%Y %H:%M")
        
        start_ts = start_dt.timestamp()
        end_ts = end_dt.timestamp()
        
        if start_ts > end_ts:
            messagebox.showwarning("Fehler", "Startzeit darf nicht nach der Endzeit liegen.")
            return
    except ValueError:
        messagebox.showerror("Eingabefehler", "Bitte das Format beachten:\nDatum: TT.MM.JJJJ\nZeit: HH:MM")
        return

    # 3. Dateien scannen
    lbl_status.config(text=f"Status: Scanne {target_dir} ...")
    root.update()
    
    found_count = 0
    
    # Hilfsfunktion zum Prüfen und Hinzufügen einer Datei
    def check_and_add_file(file_path, file_name):
        nonlocal found_count
        try:
            file_mtime = os.path.getmtime(file_path)
            if start_ts <= file_mtime <= end_ts:
                file_time_str = datetime.datetime.fromtimestamp(file_mtime).strftime('%H:%M:%S')
                display_text = f"{file_name}  (Geändert: {file_time_str})"
                listbox.insert(tk.END, display_text)
                # Wir speichern den vollen Pfad, um ihn später sicher kopieren zu können
                current_found_files.append((display_text, file_path))
                found_count += 1
        except (FileNotFoundError, PermissionError):
            pass

    try:
        if recursive:
            # os.walk durchsucht auch alle Unterordner (wichtig für AutoWiederherstellen)
            for root_dir, dirs, files in os.walk(target_dir):
                for f in files:
                    if f.lower().endswith(valid_ext):
                        full_path = os.path.join(root_dir, f)
                        check_and_add_file(full_path, f)
        else:
            for f in os.listdir(target_dir):
                if f.lower().endswith(valid_ext):
                    full_path = os.path.join(target_dir, f)
                    check_and_add_file(full_path, f)
                    
        lbl_status.config(text=f"Status: {found_count} Dateien im Zeitraum gefunden.")
        
        if found_count > 0:
            btn_recover.config(state=tk.NORMAL)
        else:
            btn_recover.config(state=tk.DISABLED)
            
    except Exception as e:
        messagebox.showerror("Fehler", f"Der Ordner konnte nicht gescannt werden.\n{e}")

def recover_files():
    """Kopiert die gefundenen Dateien auf den Desktop."""
    recovery_dir = get_recovery_folder()
    
    if not current_found_files:
        return
        
    lbl_status.config(text="Status: Kopiere Dateien... Bitte warten.")
    root.update()
    
    success_count = 0
    error_count = 0
    
    mode_prefixes = {
        "temp": "Temp_",
        "autorecover": "AutoSave_",
        "unsaved": "Unsaved_",
        "custom": "Netzwerk_"
    }
    prefix = mode_prefixes.get(search_mode.get(), "Retter_")
    
    for display_text, full_source_path in current_found_files:
        # Echten Dateinamen aus dem Pfad holen
        filename = os.path.basename(full_source_path)
        base_name, ext = os.path.splitext(filename)
        
        # Wenn es eine .tmp Datei ist, zwingen wir sie zu .xls
        # Wenn es schon eine .xlsb oder .asd ist, behalten wir die Endung für Excel
        if ext.lower() == '.tmp':
            final_ext = '.xls'
        else:
            final_ext = ext
            
        dest = os.path.join(recovery_dir, f"{prefix}{base_name}{final_ext}")
        
        try:
            shutil.copy2(full_source_path, dest)
            success_count += 1
        except Exception:
            error_count += 1
            
    lbl_status.config(text=f"Status: Fertig! {success_count} kopiert, {error_count} blockiert.")
    messagebox.showinfo(
        "Abgeschlossen", 
        f"Es wurden {success_count} Dateien nach\n'{recovery_dir}'\nkopiert.\n\nTipp: Öffne die Dateien einfach per Doppelklick in Excel."
    )

# --- GUI Setup ---
root = tk.Tk()
root.title("Excel Retter - Ultimate Edition")
root.geometry("600x700")
root.configure(padx=20, pady=20)

# --- Bereich: Wo soll gesucht werden? ---
frame_location = tk.LabelFrame(root, text="Wo soll gesucht werden?", padx=10, pady=10)
frame_location.pack(fill=tk.X, pady=(0, 15))

search_mode = tk.StringVar(value="temp")

# Option 1: Temp
tk.Radiobutton(frame_location, text="1. Lokaler Temp-Ordner (Sucht nach .tmp Dateien)", variable=search_mode, value="temp").grid(row=0, column=0, sticky="w", columnspan=2, pady=2)

# Option 2: AutoWiederherstellen (NEU)
tk.Radiobutton(frame_location, text="2. Excel AutoWiederherstellen (Sucht nach .xlsb / .asd Backups)", variable=search_mode, value="autorecover").grid(row=1, column=0, sticky="w", columnspan=2, pady=2)

# Option 3: Ungespeicherte Dateien (NEU)
tk.Radiobutton(frame_location, text="3. Excel 'Nicht gespeichert' Ordner (Sucht nach abgebrochenen Dateien)", variable=search_mode, value="unsaved").grid(row=2, column=0, sticky="w", columnspan=2, pady=2)

# Option 4: Netzwerk
tk.Radiobutton(frame_location, text="4. Bestimmten Ordner / Netzlaufwerk scannen:", variable=search_mode, value="custom").grid(row=3, column=0, sticky="w", pady=(10, 2))

entry_custom_path = tk.Entry(frame_location, width=45, state="readonly")
entry_custom_path.grid(row=4, column=0, sticky="w", padx=(25, 0), pady=5)

btn_browse = tk.Button(frame_location, text="Ordner auswählen...", command=browse_folder)
btn_browse.grid(row=4, column=1, padx=10)


# --- Bereich: Filter ---
now = datetime.datetime.now()
two_hours_ago = now - datetime.timedelta(hours=2)

frame_filter = tk.LabelFrame(root, text="Zeitraum eingrenzen (Wann ist das Problem passiert?)", padx=10, pady=10)
frame_filter.pack(fill=tk.X, pady=(0, 15))

tk.Label(frame_filter, text="Datum (TT.MM.JJJJ):").grid(row=0, column=0, sticky="w", pady=5)
entry_date = tk.Entry(frame_filter, width=15)
entry_date.insert(0, now.strftime("%d.%m.%Y"))
entry_date.grid(row=0, column=1, sticky="w", padx=10)

tk.Label(frame_filter, text="Startzeit (HH:MM):").grid(row=1, column=0, sticky="w", pady=5)
entry_start = tk.Entry(frame_filter, width=10)
entry_start.insert(0, two_hours_ago.strftime("%H:%M"))
entry_start.grid(row=1, column=1, sticky="w", padx=10)

tk.Label(frame_filter, text="Endzeit (HH:MM):").grid(row=2, column=0, sticky="w", pady=5)
entry_end = tk.Entry(frame_filter, width=10)
entry_end.insert(0, now.strftime("%H:%M"))
entry_end.grid(row=2, column=1, sticky="w", padx=10)

# --- Buttons ---
frame_buttons = tk.Frame(root)
frame_buttons.pack(fill=tk.X, pady=(0, 10))

btn_scan = tk.Button(frame_buttons, text="1. Suchen", command=scan_files, width=15, bg="#e0e0e0")
btn_scan.pack(side=tk.LEFT, padx=(0, 10))

btn_recover = tk.Button(frame_buttons, text="2. Dateien auf Desktop retten", command=recover_files, bg="#4CAF50", fg="white", state=tk.DISABLED)
btn_recover.pack(side=tk.LEFT)

# --- Liste ---
frame_list = tk.Frame(root)
frame_list.pack(fill=tk.BOTH, expand=True)

scrollbar = tk.Scrollbar(frame_list)
scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

listbox = tk.Listbox(frame_list, yscrollcommand=scrollbar.set, selectmode=tk.NONE)
listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
scrollbar.config(command=listbox.yview)

# --- Status ---
lbl_status = tk.Label(root, text="Status: Bereit.", fg="blue")
lbl_status.pack(anchor="w", pady=(10, 0))

root.mainloop()