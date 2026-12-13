import excel_reader
import tkinter as tk
from tkinter import filedialog
import label_filler
import new_filler

# file upload helper function
def import_file():
    file_path = filedialog.askopenfilename(title="Select a file", filetypes=[("Excel files", "*.xlsx")])
    if file_path:
        # Process the selected file (you can replace this with your own logic)
        print("Selected file:", file_path)

        new_data = excel_reader.import_and_get_data(file_path)

        file_path_docx = file_path.replace(".xlsx", "")
        new_filler.fill_labels(new_data, output_name=file_path_docx)
        print(file_path_docx)

        # return file_path


window = tk.Tk()
window.title("Label printer")
window.minsize(width=500, height=300)

instruction_text = tk.Label(text="Click on the button to upload an excel file. You can print a max of 45 labels per run. so go on do it", font=("Arial", 12, "bold"), padx=20)
instruction_text.pack()

import_button = tk.Button(window, text="Import File", command=import_file, padx=20, pady=10)
# import_button.place(x=200, y=30)
import_button.pack(pady=30)


# test = excel_reader.import_and_get_data("label_input.xlsx")

# new_filler.fill_labels(test)



window.mainloop()