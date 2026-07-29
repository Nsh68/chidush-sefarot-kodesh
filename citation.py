import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# שימוש בלוגיקה המשותפת של השרת (Claude + כתיבת Excel) — מקור אמת אחד
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from backend.ocr_settings import ocr_api_key  # noqa: E402
from backend.source_extractor import (  # noqa: E402
    extract_sources,
    write_sources_xlsx,
)


class TorahSourceExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("מחלץ מקורות מידע תורניים - מחולל Excel")
        self.root.geometry("800x650")
        self.setup_ui()

    def setup_ui(self):
        main_frame = ttk.Frame(self.root, padding="15")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # שדה מפתח API של Claude (Anthropic)
        ttk.Label(
            main_frame,
            text="מפתח API של Claude (Anthropic) — נטען אוטומטית מ־.env אם קיים:",
            font=("Arial", 10, "bold"),
        ).pack(anchor=tk.E)
        self.api_key_entry = ttk.Entry(main_frame, width=70, show="*")
        self.api_key_entry.pack(fill=tk.X, pady=(2, 10))

        env_key = ocr_api_key()
        if env_key:
            self.api_key_entry.insert(0, env_key)

        # שדה הזנת טקסט
        ttk.Label(
            main_frame,
            text="הזן את הטקסט לבדיקה וחילוץ מקורות:",
            font=("Arial", 10, "bold"),
        ).pack(anchor=tk.E)
        self.text_input = tk.Text(main_frame, height=12, wrap=tk.WORD, font=("Arial", 11))
        self.text_input.pack(fill=tk.BOTH, expand=True, pady=(2, 10))

        # כפתור הפעלה
        self.process_btn = ttk.Button(
            main_frame, text="חלץ מקורות וצור קובץ Excel", command=self.process_text
        )
        self.process_btn.pack(pady=10)

        # שורת סטטוס
        self.status_label = ttk.Label(
            main_frame, text="מוכן לעבודה", font=("Arial", 10), foreground="gray"
        )
        self.status_label.pack(anchor=tk.E)

    def set_status(self, text, color="black"):
        self.status_label.config(text=text, foreground=color)

    def process_text(self):
        api_key = self.api_key_entry.get().strip() or (ocr_api_key() or "")
        input_text = self.text_input.get("1.0", tk.END).strip()

        if not api_key:
            messagebox.showwarning(
                "שגיאה",
                "לא נמצא מפתח API של Claude. הזן מפתח, או הוסף ל־.env: "
                "OCR_API_KEY=... (או ANTHROPIC_API_KEY=...)",
            )
            return

        if not input_text:
            messagebox.showwarning("שגיאה", "אנא הזן טקסט לבדיקה.")
            return

        # המפתח שהוקלד גובר על זה שב־.env
        os.environ["OCR_API_KEY"] = api_key

        # ריצה ברקע כדי לא להקפיא את הממשק בזמן הפנייה ל-API
        self.process_btn.config(state="disabled")
        self.set_status("מעבד נתונים ומחלץ מקורות מול Claude...", "blue")
        threading.Thread(target=self._worker, args=(input_text,), daemon=True).start()

    def _worker(self, input_text):
        try:
            result = extract_sources(input_text)
            self.root.after(0, self._on_success, result)
        except Exception as e:  # noqa: BLE001 — מוצג למשתמש
            self.root.after(0, self._on_error, str(e))

    def _on_error(self, msg):
        self.process_btn.config(state="normal")
        messagebox.showerror("שגיאה", f"ארעה שגיאה בזמן העיבוד:\n{msg}")
        self.set_status("שגיאה בעיבוד.", "red")

    def _on_success(self, result):
        self.process_btn.config(state="normal")
        rows = result.get("rows", [])

        if not rows:
            messagebox.showinfo("תוצאה", "לא נמצאו מקורות תורניים מזוהים בטקסט.")
            self.set_status("התהליך הסתיים ללא מקורות.", "black")
            return

        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
            title="שמור קובץ Excel",
            initialfile="טבלת_מקורות_מחלץ.xlsx",
        )
        if not save_path:
            self.set_status("שמירת הקובץ בוטלה.", "orange")
            return

        try:
            write_sources_xlsx(rows, save_path)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("שגיאה", f"שמירת ה-Excel נכשלה:\n{e}")
            self.set_status("שגיאה בשמירת הקובץ.", "red")
            return

        cost = result.get("cost_usd", 0)
        messagebox.showinfo(
            "הצלחה",
            f"נמצאו {len(rows)} מקורות.\n"
            f"עלות משוערת: ${cost:.4f}\n\n"
            f"הקובץ נשמר:\n{save_path}",
        )
        self.set_status(
            f"נוצרו {len(rows)} מקורות · עלות ${cost:.4f} · נשמר בהצלחה!", "green"
        )


if __name__ == "__main__":
    root = tk.Tk()
    app = TorahSourceExtractorApp(root)
    root.mainloop()
