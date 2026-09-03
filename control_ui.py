import json
import os
import sys
import subprocess
import tkinter as tk
from tkinter import messagebox

# Targeting the specific JSON file
JSON_FILE = "ai_valuations.json"


class JSONUpdaterUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Valuation JSON Ingestion")
        self.geometry("500x520")
        self.configure(bg="#0F172A")

        # Center Window
        self.update_idletasks()
        x = (self.winfo_screenwidth() - 500) // 2
        y = (self.winfo_screenheight() - 520) // 2
        self.geometry(f"+{x}+{y}")

        self._build_ui()

    def _build_ui(self):
        lbl = tk.Label(
            self,
            text="Paste Downstream Valuation JSON:",
            font=("Segoe UI", 12, "bold"),
            bg="#0F172A",
            fg="#F8FAFC"
        )
        lbl.pack(pady=(15, 5))

        self.text_area = tk.Text(
            self,
            height=16,
            width=55,
            bg="#1E293B",
            fg="#F8FAFC",
            insertbackground="white",
            font=("Consolas", 10)
        )
        self.text_area.pack(padx=20, pady=5)

        # Database Sync Button
        btn_frame = tk.Frame(self, bg="#0F172A")
        btn_frame.pack(pady=(10, 5))

        submit_btn = tk.Button(
            btn_frame,
            text="Sync to Database",
            command=self.process_json,
            bg="#3B82F6",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padx=15,
            pady=5,
            cursor="hand2"
        )
        submit_btn.pack()

        # UI Separator
        separator = tk.Frame(self, bg="#334155", height=1)
        separator.pack(fill="x", padx=40, pady=15)

        # PDF Generation Button
        pdf_btn = tk.Button(
            self,
            text="Update Screener PDF",
            command=self.generate_pdf,
            bg="#10B981",  # Emerald green for distinction
            fg="white",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padx=15,
            pady=5,
            cursor="hand2"
        )
        pdf_btn.pack()

    def process_json(self):
        raw_text = self.text_area.get("1.0", tk.END).strip()
        if not raw_text:
            messagebox.showwarning("Empty", "Please paste a JSON payload.")
            return

        try:
            new_entry = json.loads(raw_text)
            ticker = new_entry.get("ticker")

            if not ticker:
                messagebox.showerror("Invalid Payload", "JSON must contain a 'ticker' key.")
                return

            # Load existing database
            if os.path.exists(JSON_FILE):
                with open(JSON_FILE, "r", encoding="utf-8") as f:
                    db = json.load(f)
            else:
                db = []

            if not isinstance(db, list):
                db = [db]

            # Append or Replace completely
            updated = False
            for idx, existing_entry in enumerate(db):
                if existing_entry.get("ticker") == ticker:
                    db[idx] = new_entry  # Completely replaces the existing block
                    updated = True
                    break

            if not updated:
                db.append(new_entry)

            # Save back to file
            with open(JSON_FILE, "w", encoding="utf-8") as f:
                json.dump(db, f, indent=2, ensure_ascii=False)

            action = "updated and replaced" if updated else "appended"
            messagebox.showinfo("Success", f"Successfully {action} {ticker} in the database.")
            self.text_area.delete("1.0", tk.END)

        except json.JSONDecodeError:
            messagebox.showerror("Format Error", "Invalid JSON. Please ensure brackets and quotes are correct.")
        except Exception as e:
            messagebox.showerror("Error", f"An unexpected error occurred: {str(e)}")

    def generate_pdf(self):
        if not os.path.exists("screener_pdf.py"):
            messagebox.showerror("Missing Script", "Could not find 'screener_pdf.py' in the current directory.")
            return

        try:
            # Execute screener_pdf.py natively, passing the active JSON file as an argument
            subprocess.run(
                [sys.executable, "screener_pdf.py", JSON_FILE, "Screener_Report.pdf"],
                check=True
            )
            messagebox.showinfo("Success", "Screener PDF successfully generated and saved.")
        except subprocess.CalledProcessError as e:
            messagebox.showerror("Execution Error", f"The PDF generation script failed.\n\nDetails: {e}")
        except Exception as e:
            messagebox.showerror("Error", f"An unexpected error occurred: {str(e)}")


if __name__ == "__main__":
    app = JSONUpdaterUI()
    app.mainloop()