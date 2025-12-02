"""
Easy Invoice Generator GUI
Simple interface for accounts department to generate 2026 invoices.
"""

import os
import sys
import threading
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

import config
from cuta_invoice_generator import InvoiceGenerator, process_all_files


class InvoiceGeneratorGUI:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Invoice Generator 2026")
        self.root.geometry("900x600")

        self.input_files: list[str] = []
        self.output_dir_var = tk.StringVar(
            value=os.path.join(os.getcwd(), "invoices_2026")
        )

        self.company_name = tk.StringVar(value=config.COMPANY_NAME)
        self.company_phone = tk.StringVar(value=config.COMPANY_PHONE)
        self.company_email = tk.StringVar(value=config.COMPANY_EMAIL)

        self.fee_increase = tk.StringVar(
            value=str(getattr(config, "FEE_INCREASE_PERCENT", 3.0))
        )

        self.status_var = tk.StringVar(value="Ready")

        self._build_ui()

    # ------------------------------------------------------------------
    # UI
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        main_frame = ttk.Frame(self.root, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Company info frame
        company_frame = ttk.LabelFrame(main_frame, text="Company Information")
        company_frame.grid(row=0, column=0, columnspan=3, sticky="ew", padx=5, pady=5)

        ttk.Label(company_frame, text="Company Name:").grid(
            row=0, column=0, sticky="w", padx=5, pady=2
        )
        ttk.Entry(company_frame, textvariable=self.company_name, width=40).grid(
            row=0, column=1, sticky="w", padx=5, pady=2
        )

        ttk.Label(company_frame, text="Phone:").grid(
            row=1, column=0, sticky="w", padx=5, pady=2
        )
        ttk.Entry(company_frame, textvariable=self.company_phone, width=30).grid(
            row=1, column=1, sticky="w", padx=5, pady=2
        )

        ttk.Label(company_frame, text="Email:").grid(
            row=2, column=0, sticky="w", padx=5, pady=2
        )
        ttk.Entry(company_frame, textvariable=self.company_email, width=40).grid(
            row=2, column=1, sticky="w", padx=5, pady=2
        )

        # Fee increase frame
        fee_frame = ttk.LabelFrame(main_frame, text="Fee Settings")
        fee_frame.grid(row=1, column=0, columnspan=3, sticky="ew", padx=5, pady=5)

        ttk.Label(fee_frame, text="Fee increase percentage for 2026:").grid(
            row=0, column=0, sticky="w", padx=5, pady=2
        )
        ttk.Entry(fee_frame, textvariable=self.fee_increase, width=10).grid(
            row=0, column=1, sticky="w", padx=5, pady=2
        )
        ttk.Label(fee_frame, text="%").grid(
            row=0, column=2, sticky="w", padx=2, pady=2
        )

        # Input files frame
        files_frame = ttk.LabelFrame(main_frame, text="Input Excel Files")
        files_frame.grid(row=2, column=0, rowspan=2, sticky="nsew", padx=5, pady=5)

        self.files_listbox = tk.Listbox(files_frame, height=10, selectmode=tk.EXTENDED)
        self.files_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)

        files_scrollbar = ttk.Scrollbar(
            files_frame, orient=tk.VERTICAL, command=self.files_listbox.yview
        )
        files_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.files_listbox.config(yscrollcommand=files_scrollbar.set)

        btns_frame = ttk.Frame(main_frame)
        btns_frame.grid(row=2, column=1, sticky="n", padx=5, pady=5)

        ttk.Button(btns_frame, text="Add Excel Files", command=self.add_files).grid(
            row=0, column=0, sticky="ew", padx=2, pady=2
        )
        ttk.Button(
            btns_frame, text="Remove Selected", command=self.remove_selected
        ).grid(row=1, column=0, sticky="ew", padx=2, pady=2)
        ttk.Button(btns_frame, text="Clear List", command=self.clear_files).grid(
            row=2, column=0, sticky="ew", padx=2, pady=2
        )

        # Output folder
        output_frame = ttk.LabelFrame(main_frame, text="Output Settings")
        output_frame.grid(row=3, column=1, sticky="ew", padx=5, pady=5)

        ttk.Label(output_frame, text="Output folder:").grid(
            row=0, column=0, sticky="w", padx=5, pady=2
        )
        ttk.Entry(output_frame, textvariable=self.output_dir_var, width=40).grid(
            row=0, column=1, sticky="w", padx=5, pady=2
        )
        ttk.Button(output_frame, text="Browse...", command=self.browse_output).grid(
            row=0, column=2, sticky="w", padx=5, pady=2
        )

        # Log window
        log_frame = ttk.LabelFrame(main_frame, text="Log")
        log_frame.grid(row=2, column=2, rowspan=2, sticky="nsew", padx=5, pady=5)

        self.log_text = scrolledtext.ScrolledText(
            log_frame, width=40, height=15, state="disabled"
        )
        self.log_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # Action buttons
        action_frame = ttk.Frame(main_frame)
        action_frame.grid(row=4, column=0, columnspan=3, pady=10)

        self.generate_btn = ttk.Button(
            action_frame,
            text="Generate Invoices",
            command=self.generate_invoices,
            style="Accent.TButton",
        )
        self.generate_btn.pack(side=tk.LEFT, padx=10)

        ttk.Button(
            action_frame,
            text="Preview First Invoice",
            command=self.preview_invoice,
        ).pack(side=tk.LEFT, padx=10)

        ttk.Button(
            action_frame, text="Open Output Folder", command=self.open_output_folder
        ).pack(side=tk.LEFT, padx=10)

        # Status bar
        status_bar = ttk.Label(
            self.root, textvariable=self.status_var, anchor="w", relief=tk.SUNKEN
        )
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        # Configure grid weights
        main_frame.columnconfigure(0, weight=2)
        main_frame.columnconfigure(1, weight=0)
        main_frame.columnconfigure(2, weight=2)
        main_frame.rowconfigure(2, weight=1)
        main_frame.rowconfigure(3, weight=1)

    # ------------------------------------------------------------------
    # Logging
    # ------------------------------------------------------------------
    def log_message(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.log_text.configure(state="disabled")
        self.log_text.see(tk.END)

    # ------------------------------------------------------------------
    # File handling
    # ------------------------------------------------------------------
    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Select Excel files",
            filetypes=[("Excel Files", "*.xlsx *.xlsm")],
        )
        for p in paths:
            if p not in self.input_files:
                self.input_files.append(p)
                self.files_listbox.insert(tk.END, p)

    def remove_selected(self) -> None:
        selection = list(self.files_listbox.curselection())
        if not selection:
            return
        for index in reversed(selection):
            path = self.files_listbox.get(index)
            if path in self.input_files:
                self.input_files.remove(path)
            self.files_listbox.delete(index)

    def clear_files(self) -> None:
        self.input_files.clear()
        self.files_listbox.delete(0, tk.END)

    def browse_output(self) -> None:
        directory = filedialog.askdirectory(
            title="Select output folder", mustexist=False
        )
        if directory:
            self.output_dir_var.set(directory)

    # ------------------------------------------------------------------
    # Preview
    # ------------------------------------------------------------------
    def preview_invoice(self) -> None:
        if not self.input_files:
            messagebox.showwarning("No Files", "Please add at least one Excel file.")
            return

        try:
            fee_increase = float(self.fee_increase.get())
            if fee_increase < 0 or fee_increase > 100:
                raise ValueError()
        except Exception:
            messagebox.showerror(
                "Invalid Input",
                "Please enter a valid fee increase percentage (0-100).",
            )
            return

        file_path = self.input_files[0]

        company_config = {
            "company_name": self.company_name.get() or config.COMPANY_NAME,
            "company_address": config.COMPANY_ADDRESS,
            "company_city": config.COMPANY_CITY,
            "company_phone": self.company_phone.get() or config.COMPANY_PHONE,
            "company_email": self.company_email.get() or config.COMPANY_EMAIL,
            "company_website": getattr(config, "COMPANY_WEBSITE", ""),
            "logo_path": getattr(config, "LOGO_PATH", None),
        }

        generator = InvoiceGenerator(
            company_name=company_config["company_name"],
            company_address=company_config["company_address"],
            company_city=company_config["company_city"],
            company_phone=company_config["company_phone"],
            company_email=company_config["company_email"],
            company_website=company_config["company_website"],
            logo_path=company_config["logo_path"],
            fee_increase_percent=fee_increase,
        )

        try:
            self.log_message(f"Preview: reading members from {os.path.basename(file_path)}")
            members = generator.read_excel_file(file_path)
            if not members:
                messagebox.showwarning(
                    "No Members Found",
                    "No valid members were found in the selected file.",
                )
                return

            member = members[0]
            fees_2026 = generator.calculate_2026_fees(member)

            base_output_dir = self.output_dir_var.get()
            preview_dir = os.path.join(base_output_dir, "_preview")
            os.makedirs(preview_dir, exist_ok=True)

            filename = generator.build_filename(member).replace(".pdf", "_PREVIEW.pdf")
            preview_path = os.path.join(preview_dir, filename)

            invoice_number = f"{generator.invoice_prefix}{member.get('iMIS_ID')}"
            generator.generate_invoice_pdf(
                member,
                fees_2026,
                preview_path,
                invoice_number=invoice_number,
            )

            self.log_message(f"Preview invoice created: {preview_path}")

            # Open PDF in default viewer
            if os.name == "nt":
                os.startfile(preview_path)
            elif sys.platform == "darwin":
                os.system(f'open "{preview_path}"')
            else:
                os.system(f'xdg-open "{preview_path}"')

            messagebox.showinfo(
                "Preview Generated",
                f"A preview invoice has been created and opened.\n\n{preview_path}",
            )
            self.status_var.set("Preview invoice generated")
        except Exception as e:
            self.log_message(f"ERROR during preview: {e}")
            messagebox.showerror(
                "Preview Error",
                f"An error occurred while generating the preview:\n\n{e}",
            )
            self.status_var.set("Preview error")

    # ------------------------------------------------------------------
    # Invoice generation
    # ------------------------------------------------------------------
    def generate_invoices(self) -> None:
        if not self.input_files:
            messagebox.showwarning(
                "No Files", "Please add at least one Excel file to generate invoices."
            )
            return

        try:
            fee_increase = float(self.fee_increase.get())
            if fee_increase < 0 or fee_increase > 100:
                raise ValueError()
        except Exception:
            messagebox.showerror(
                "Invalid Input",
                "Please enter a valid fee increase percentage (0-100).",
            )
            return

        output_dir = self.output_dir_var.get()
        if not output_dir:
            messagebox.showwarning(
                "No Output Folder",
                "Please choose an output folder for the invoices.",
            )
            return

        self.generate_btn.config(state=tk.DISABLED)
        self.status_var.set("Generating invoices...")

        def worker():
            try:
                self.log_message("Starting invoice generation...")
                process_all_files(
                    self.input_files,
                    output_dir,
                    fee_increase_percent=fee_increase,
                    log_callback=self.log_message,
                )
                self.status_var.set("Done")
                self.log_message("Invoice generation completed.")
                messagebox.showinfo(
                    "Completed",
                    f"Invoices have been generated in:\n{output_dir}",
                )
            except Exception as e:
                self.log_message(f"ERROR: {e}")
                messagebox.showerror(
                    "Error",
                    f"An error occurred while generating invoices:\n\n{e}",
                )
                self.status_var.set("Error")
            finally:
                self.generate_btn.config(state=tk.NORMAL)

        threading.Thread(target=worker, daemon=True).start()

    # ------------------------------------------------------------------
    # Misc helpers
    # ------------------------------------------------------------------
    def open_output_folder(self) -> None:
        path = self.output_dir_var.get()
        if not path or not os.path.isdir(path):
            messagebox.showwarning(
                "Folder not found",
                "The output folder does not exist yet. Generate invoices first.",
            )
            return

        if os.name == "nt":
            os.startfile(path)
        elif sys.platform == "darwin":
            os.system(f'open "{path}"')
        else:
            os.system(f'xdg-open "{path}"')


def main() -> None:
    root = tk.Tk()

    style = ttk.Style()
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    style.configure(
        "Accent.TButton",
        foreground="white",
        background="#007bff",
        font=("Arial", 10, "bold"),
    )

    app = InvoiceGeneratorGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
