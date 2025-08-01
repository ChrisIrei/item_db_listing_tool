import pandas as pd
from pathlib import Path
import tkinter as tk
from tkinter import messagebox



path = input("Paste the path to the Excel file: ").strip()
excel_path = Path(path)
x = 1

# Just to have something
if not excel_path.exists():
    df_init = pd.DataFrame({
        'Barcode': ['123456789012', '987654321098'],
        'Product': ['Μπανάνα', 'Μήλο'],
        'Price': [0.50, 0.70]
    })
    df_init.to_excel(excel_path, index=False, engine='openpyxl')

df = pd.read_excel(excel_path, engine='openpyxl')


def check_barcode(event=None):
    global df
    barcode = barcode_entry.get().strip()

    if not barcode:
        messagebox.showwarning("Input Error", "Please enter a barcode.")
        return

    matches = df[df['Barcode'].astype(str) == barcode]

    if not matches.empty:
        result_label.config(
            text=f"Found:\nProduct: {matches.iloc[0]['Product']}\nPrice: €{matches.iloc[0]['Price']}")
        name_entry.delete(0, tk.END)
        price_entry.delete(0, tk.END)
    else:
        result_label.config(text="Product not found.")


def add_product(event=None):
    global df
    barcode = barcode_entry.get().strip()
    name = name_entry.get().strip()
    price_text = price_entry.get().strip()

    if not (barcode and name and price_text):
        messagebox.showerror("Error", "Fill in all fields.")
        return

    try:
        price = float(price_text)
    except ValueError:
        messagebox.showerror("Error", "Invalid price.")
        return

    if barcode in df['Barcode'].astype(str).values:
        messagebox.showinfo("Info", "This barcode already exists.")
        return

    new_row = pd.DataFrame([{
        'Barcode': barcode,
        'Product': name,
        'Price': price
    }])
    df = pd.concat([df, new_row], ignore_index=True)
    df.to_excel(excel_path, index=False, engine='openpyxl')
    messagebox.showinfo("Success", "Product added.")
    barcode_entry.delete(0, tk.END)
    name_entry.delete(0, tk.END)
    price_entry.delete(0, tk.END)
    result_label.config(text="")

def edit_product():
    global df
    barcode = barcode_entry.get().strip()
    name = name_entry.get().strip()
    price_text = price_entry.get().strip()

    if not barcode:
        messagebox.showerror("Error", "Barcode is required to edit a product.")
        return

    if barcode not in df['Barcode'].astype(str).values:
        messagebox.showinfo("Info", "This barcode does not exist.")
        return

    idx = df[df['Barcode'].astype(str) == barcode].index[0]

    if name:
        df.at[idx, 'Product'] = name

    if price_text:
        try:
            price = float(price_text)
            df.at[idx, 'Price'] = price
        except ValueError:
            messagebox.showerror("Error", "Invalid price format.")
            return

    df.to_excel(excel_path, index=False, engine='openpyxl')
    messagebox.showinfo("Success", "✅ Product updated.")
    barcode_entry.delete(0, tk.END)
    name_entry.delete(0, tk.END)
    price_entry.delete(0, tk.END)
    result_label.config(text="")





# GUI

root = tk.Tk()
root.title("Barcode Scanner")
root.configure(bg="#1e1e1e")
root.geometry("400x400")

style_opts = {"font": ("Segoe UI", 12), "bg": "#1e1e1e", "fg": "#ffffff"}

tk.Label(root, text="🔍 Scan Barcode:", **style_opts).pack(pady=(20, 0))
barcode_entry = tk.Entry(root, font=("Segoe UI", 14), width=25, bg="#333", fg="#0f0", insertbackground='white')
barcode_entry.pack(pady=5)
barcode_entry.bind("<Return>", check_barcode)

tk.Button(root, text="Check", command=check_barcode, font=("Segoe UI", 11), bg="#0055aa", fg="white").pack(pady=10)

result_label = tk.Label(root, text="", font=("Arial"), justify= "left" )
result_label.pack(pady=5)

tk.Label(root, text="📝 Product Name:", **style_opts).pack(pady=(20, 0))
name_entry = tk.Entry(root, font=("Segoe UI", 12), width=30, bg="#333", fg="white", insertbackground='white')
name_entry.pack(pady=5)

tk.Label(root, text="💰 Price (€):", **style_opts).pack(pady=(10, 0))
price_entry = tk.Entry(root, font=("Segoe UI", 12), width=30, bg="#333", fg="white", insertbackground='white')
price_entry.pack(pady=5)

tk.Button(root, text="➕ Add Product", command=add_product, font=("Segoe UI", 11), bg="#228833", fg="white").pack(pady=10)
tk.Button(root, text="✏️ Edit Product", command=edit_product, font=("Segoe UI", 11), bg="#aa6600", fg="white").pack(pady=5)

root.mainloop()


