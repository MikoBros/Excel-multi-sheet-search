import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl

def choosefile():
    file_path = filedialog.askopenfilename(
        filetypes=[("Pliki Excel", "*.xlsx *.xlsm *.xltx *.xltm")]
    )
    if file_path:
        file_entry.delete(0, tk.END)
        file_entry.insert(0, file_path)
        clear_results()

def clear_results():
    for row in results_tree.get_children():
        results_tree.delete(row)

def search_in_excel():
    file_path = file_entry.get()
    search_text = search_entry.get()

    clear_results()

    if not file_path:
        messagebox.showerror("Błąd", "Nie wybrano pliku.")
        return
    if not search_text:
        messagebox.showerror("Błąd", "Nie podano tekstu do wyszukania.")
        return

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        found_any = False

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows():
                for cell in row:
                    val = cell.value
                    if val is not None and search_text in str(val):
                        results_tree.insert("", tk.END, values=(sheet_name, cell.coordinate, val))
                        found_any = True

        if not found_any:
            messagebox.showinfo("Wynik", f"Nie znaleziono komórek z tekstem: {search_text}")
    except Exception as e:
        messagebox.showerror("Błąd", f"Nie można otworzyć pliku:\n{e}")

def show_window():
    global file_entry, search_entry, results_tree
    win = tk.Tk()
    win.title("Wyszukiwanie w Excelu")
    win.geometry("800x400")

    file_frame = tk.Frame(win)
    file_frame.pack(padx=10, pady=5, fill="x")

    file_entry = tk.Entry(file_frame)
    file_entry.pack(side="left", expand=True, fill="x")

    file_button = tk.Button(file_frame, text="Wybierz plik", command=choosefile)
    file_button.pack(side="right")

    search_label = tk.Label(win, text="Tekst do wyszukania:")
    search_label.pack(padx=10, pady=5)

    search_entry = tk.Entry(win)
    search_entry.pack(padx=10, pady=5, fill="x")

    search_button = tk.Button(win, text="Szukaj", command=search_in_excel)
    search_button.pack(pady=10)

    columns = ("Arkusz", "Komórka", "Wartość")
    results_tree = ttk.Treeview(win, columns=columns, show='headings', height=15)
    results_tree.heading("Arkusz", text="Arkusz")
    results_tree.heading("Komórka", text="Komórka")
    results_tree.heading("Wartość", text="Wartość")
    results_tree.column("Arkusz", width=100)
    results_tree.column("Komórka", width=100)
    results_tree.column("Wartość", width=300)
    
    scrollbar = tk.Scrollbar(win, orient="vertical", command=results_tree.yview)
    results_tree.configure(yscrollcommand=scrollbar.set)

    results_tree.pack(side="left", fill="both", expand=True, padx=10, pady=10)
    scrollbar.pack(side="right", fill="y")

    win.mainloop()

if __name__ == "__main__":
    show_window()