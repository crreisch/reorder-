import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import seaborn as sns
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import pandas as pd
import os

# --- Hard-coded defaults ---
default_x = "Sample Label"   # Replace with your preferred default column name
default_y = "Area"      # Replace with your preferred default numeric column

class BarplotReorderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Seaborn Barplot Reorder GUI")

        self.df = None
        self.categories = []
        self.filepath = None
        self.canvas = None

        # --- File selection frame ---
        file_frame = ttk.Frame(root, padding=10)
        file_frame.pack(fill="x")

        ttk.Label(file_frame, text="Excel File:").pack(side="left")
        self.file_var = tk.StringVar()
        ttk.Entry(file_frame, textvariable=self.file_var, width=40).pack(side="left", padx=5)
        ttk.Button(file_frame, text="Browse", command=self.load_file).pack(side="left")

        # --- Column selection ---
        col_frame = ttk.Frame(root, padding=10)
        col_frame.pack(fill="x")

        ttk.Label(col_frame, text="Category (x):").grid(row=0, column=0, sticky="w")
        self.xcol_var = tk.StringVar()
        self.xcol_combo = ttk.Combobox(col_frame, textvariable=self.xcol_var, state="readonly")
        self.xcol_combo.grid(row=0, column=1, padx=5)
        self.xcol_var.trace("w", lambda *args: self.update_plot())

        ttk.Label(col_frame, text="Value (y):").grid(row=0, column=2, sticky="w")
        self.ycol_var = tk.StringVar()
        self.ycol_combo = ttk.Combobox(col_frame, textvariable=self.ycol_var, state="readonly")
        self.ycol_combo.grid(row=0, column=3, padx=5)
        self.ycol_var.trace("w", lambda *args: self.update_plot())

        ttk.Button(col_frame, text="Load Columns", command=self.load_columns).grid(row=0, column=4, padx=5)

        # --- Axis + Orientation options ---
        options_frame = ttk.Frame(root, padding=10)
        options_frame.pack(fill="x")

        # self.switch_var = tk.BooleanVar(value=False)
        # ttk.Checkbutton(options_frame, text="Switch X and Y axes", variable=self.switch_var,
        #                 command=self.update_plot).pack(side="left", padx=5)

        ttk.Label(options_frame, text="Orientation:").pack(side="left")
        self.orientation_var = tk.StringVar(value="vertical")
        orientation_menu = ttk.Combobox(options_frame, textvariable=self.orientation_var,
                                        values=["vertical", "horizontal"], state="readonly")
        orientation_menu.pack(side="left", padx=5)
        self.orientation_var.trace("w", lambda *args: self.update_plot())

        # --- Figure size controls ---
        size_frame = ttk.Frame(root, padding=10)
        size_frame.pack(fill="x")

        ttk.Label(size_frame, text="Width:").pack(side="left")
        self.fig_width_var = tk.DoubleVar(value=8)
        ttk.Entry(size_frame, textvariable=self.fig_width_var, width=5).pack(side="left", padx=5)
        self.fig_width_var.trace("w", lambda *args: self.update_plot())

        ttk.Label(size_frame, text="Height:").pack(side="left")
        self.fig_height_var = tk.DoubleVar(value=5)
        ttk.Entry(size_frame, textvariable=self.fig_height_var, width=5).pack(side="left", padx=5)
        self.fig_height_var.trace("w", lambda *args: self.update_plot())

        # --- Reorder listbox ---
        order_frame = ttk.Frame(root, padding=10)
        order_frame.pack()

        self.listbox = tk.Listbox(order_frame, selectmode=tk.SINGLE, height=10)
        self.listbox.grid(row=0, column=0, rowspan=3)
        self.listbox.bind('<<ListboxSelect>>', lambda e: self.update_plot())

        btn_up = ttk.Button(order_frame, text="↑", command=self.move_up)
        btn_up.grid(row=0, column=1, sticky="ew")
        btn_down = ttk.Button(order_frame, text="↓", command=self.move_down)
        btn_down.grid(row=1, column=1, sticky="ew")
        btn_remove = ttk.Button(order_frame, text="Remove", command=self.remove_item)
        btn_remove.grid(row=2, column=1, sticky="ew")

        # --- Inline plot frame ---
        self.plot_frame = ttk.Frame(root)
        self.plot_frame.pack(fill="both", expand=True)

    def load_file(self):
        filepath = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if filepath:
            self.file_var.set(filepath)
            self.filepath = filepath
            try:
                self.df = pd.read_excel(filepath)
                columns = list(self.df.columns)
                self.xcol_combo["values"] = columns
                self.ycol_combo["values"] = columns

                # --- Apply hard-coded defaults ---
                self.xcol_var.set(default_x if default_x in columns else columns[0])
                self.ycol_var.set(default_y if default_y in columns else columns[1] if len(columns) > 1 else columns[0])

                # --- Auto-populate category listbox ---
                self.load_columns()

                # --- Initial plot ---
                self.update_plot()
                messagebox.showinfo("Success", f"File loaded.\nUsing defaults: X = {self.xcol_var.get()}, Y = {self.ycol_var.get()}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load file:\n{e}")

    def load_columns(self):
        if self.df is None:
            return
        xcol = self.xcol_var.get()
        if xcol not in self.df.columns:
            return
        self.categories = self.df[xcol].unique().tolist()
        self.listbox.delete(0, tk.END)
        for cat in self.categories:
            self.listbox.insert(tk.END, cat)

        self.update_plot()  # live update

    def move_up(self):
        selection = self.listbox.curselection()
        if selection:
            index = selection[0]
            if index > 0:
                item = self.listbox.get(index)
                self.listbox.delete(index)
                self.listbox.insert(index - 1, item)
                self.listbox.selection_set(index - 1)
                self.update_plot()

    def move_down(self):
        selection = self.listbox.curselection()
        if selection:
            index = selection[0]
            if index < self.listbox.size() - 1:
                item = self.listbox.get(index)
                self.listbox.delete(index)
                self.listbox.insert(index + 1, item)
                self.listbox.selection_set(index + 1)
                self.update_plot()

    def remove_item(self):
        selection = self.listbox.curselection()
        if selection:
            self.listbox.delete(selection[0])
            self.update_plot()

    def update_plot(self):
        if self.df is None:
            return

        xcol, ycol = self.xcol_var.get(), self.ycol_var.get()
        if not xcol or not ycol:
            return

        new_order = list(self.listbox.get(0, tk.END))
        # if self.switch_var.get():
        #     xcol, ycol = ycol, xcol

        width = self.fig_width_var.get()
        height = self.fig_height_var.get()

        # Clear previous plot
        for widget in self.plot_frame.winfo_children():
            widget.destroy()

        fig, ax = plt.subplots(figsize=(width, height))

        if self.orientation_var.get() == "horizontal":
            sns.barplot(x=ycol, y=xcol, data=self.df[self.df[xcol].isin(new_order)], order=new_order, color = '0.7')
            sns.swarmplot(x=ycol, y=xcol, data=self.df[self.df[xcol].isin(new_order)], order=new_order, color = 'k')

        else:
            sns.barplot(x=xcol, y=ycol, data=self.df[self.df[xcol].isin(new_order)], order=new_order, color = '0.7')
            sns.swarmplot(x=xcol, y=ycol, data=self.df[self.df[xcol].isin(new_order)], order=new_order, color = 'k')


            plt.xticks(rotation=90)

        plt.tight_layout()

        # Embed in Tkinter
        self.canvas = FigureCanvasTkAgg(fig, master=self.plot_frame)
        self.canvas.draw()
        self.canvas.get_tk_widget().pack(fill="both", expand=True)

        # Auto-save
        if self.filepath:
            folder = os.path.dirname(self.filepath)
            filename = os.path.splitext(os.path.basename(self.filepath))[0] + "_barplot.png"
            savepath = os.path.join(folder, filename)
            fig.savefig(savepath)

if __name__ == "__main__":
    root = tk.Tk()
    app = BarplotReorderApp(root)
    root.mainloop()
