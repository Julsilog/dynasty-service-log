import tkinter as tk
import fitz  # PyMuPDF (for PDF processing)
import os
import openpyxl  # For Excel handling
from openpyxl.styles import Font  # For styling Excel text

def overlay_text_on_pdf(input_pdf, output_pdf, replacements, positions, checkboxes):
    with fitz.open(input_pdf) as pdf:
        total_pages = pdf.page_count

        for page_num in range(min(total_pages, 9)):
            page = pdf[page_num]

            for field, value in replacements.items():
                if field in positions:
                    x, y = positions[field]
                    color = (0, 0.619, 0.9) if field in ["Client", "Address", "City", "Phone"] else (0.900, 0.125, 0.125)
                    page.insert_text((x, y), value, fontsize=10, fontname="helv", color=color, render_mode=0)

            for field, checked in checkboxes.items():
                if field in positions:
                    x, y = positions[field]
                    if checked:
                        page.insert_text((x, y), "X", fontsize=12, fontname="helv", color=(1, 0, 0), render_mode=0)

        pdf.save(output_pdf)
    print(f"New PDF saved as {output_pdf}")

def update_excel(client, address, phone, serial_no, city, model, make, machine_id):
    excel_path = r"C:\Users\Faraidon Mohammadi\Desktop\New Booklet\WORK ORDER & DELIVERY SHEET.xlsx"

    try:
        workbook = openpyxl.load_workbook(excel_path)
        sheet = workbook.active

        sheet["D4"] = client
        sheet["C6"] = address
        sheet["C8"] = phone
        sheet["C12"] = serial_no
        
        city_without_last_7 = city[:-12] if len(city) >= 12 else city
        sheet["I6"] = city_without_last_7
        sheet["J8"] = city[-7:] if len(city) >= 7 else ""
        sheet["I10"] = model

        sheet["C10"] = make
        sheet["D10"] = f"({machine_id})"
        
        red_font = Font(name="Castellar", color="FF0000")
        sheet["D10"].font = red_font

        new_excel_filename = f"{machine_id}_{client.replace(' ', '_')}_workOrder.xlsx"
        new_excel_path = os.path.join(os.path.dirname(excel_path), new_excel_filename)

        workbook.save(new_excel_path)
        print(f"Excel updated and saved as {new_excel_filename}")

    except Exception as e:
        print("Error updating Excel:", e)

def overlay_text():
    replacements = {
        "Client": client_entry.get(),
        "Address": address_entry.get(),
        "City": city_entry.get(),
        "Phone": phone_entry.get(),
        "Model": model_entry.get(),
        "Serial No": serial_entry.get(),
        "Machine ID": machine_entry.get(),
        "Make": make_entry.get(),
    }

    checkboxes = {
        "Fax": fax_var.get(),
        "Finisher": finisher_var.get(),
        "Mail Bin": mail_bin_var.get(),
        "LCT": lct_var.get(),
    }

    positions = {
        "Client": (190, 26),
        "Address": (190, 38),
        "City": (190, 50),
        "Phone": (190, 62),
        "Model": (489, 27),
        "Serial No": (499, 45),
        "Machine ID": (510, 63),
        "Fax": (644, 46),
        "Finisher": (644, 64),
        "Mail Bin": (713, 46),
        "LCT": (713, 64),
    }

    directory = r"C:\Users\Faraidon Mohammadi\Desktop\New Booklet"
    input_pdf = os.path.join(directory, "service_log.pdf")
    output_pdf = os.path.join(directory, f"{replacements['Machine ID']}_{replacements['Client']}_Booklet.pdf")

    if os.path.exists(input_pdf):
        overlay_text_on_pdf(input_pdf, output_pdf, replacements, positions, checkboxes)
    else:
        print(f"File {input_pdf} not found.")

    update_excel(
        replacements["Client"], replacements["Address"], replacements["Phone"],
        replacements["Serial No"], replacements["City"], replacements["Model"], replacements["Make"], replacements["Machine ID"]
    )

root = tk.Tk()
root.title("Service Log PDF & Excel Filler")

tk.Label(root, text="Client Name").grid(row=0, column=0)
client_entry = tk.Entry(root, width=50)
client_entry.grid(row=0, column=1)

tk.Label(root, text="Address").grid(row=1, column=0)
address_entry = tk.Entry(root, width=50)
address_entry.grid(row=1, column=1)

tk.Label(root, text="City").grid(row=2, column=0)
city_entry = tk.Entry(root, width=50)
city_entry.grid(row=2, column=1)

tk.Label(root, text="Phone").grid(row=3, column=0)
phone_entry = tk.Entry(root, width=50)
phone_entry.grid(row=3, column=1)

tk.Label(root, text="Model").grid(row=4, column=0)
model_entry = tk.Entry(root, width=50)
model_entry.grid(row=4, column=1)

tk.Label(root, text="Serial Number").grid(row=5, column=0)
serial_entry = tk.Entry(root, width=50)
serial_entry.grid(row=5, column=1)

tk.Label(root, text="Machine ID").grid(row=6, column=0)
machine_entry = tk.Entry(root, width=50)
machine_entry.grid(row=6, column=1)

tk.Label(root, text="Make").grid(row=7, column=0)
make_entry = tk.Entry(root, width=50)
make_entry.grid(row=7, column=1)

fax_var = tk.BooleanVar()
finisher_var = tk.BooleanVar()
mail_bin_var = tk.BooleanVar()
lct_var = tk.BooleanVar()

tk.Checkbutton(root, text="Fax", variable=fax_var).grid(row=8, column=0, sticky="w")
tk.Checkbutton(root, text="Finisher", variable=finisher_var).grid(row=8, column=1, sticky="w")
tk.Checkbutton(root, text="Mail Bin", variable=mail_bin_var).grid(row=9, column=0, sticky="w")
tk.Checkbutton(root, text="LCT", variable=lct_var).grid(row=9, column=1, sticky="w")

tk.Button(root, text="Generate PDF & Update Excel", command=overlay_text).grid(row=10, column=0, columnspan=2)

root.mainloop()
