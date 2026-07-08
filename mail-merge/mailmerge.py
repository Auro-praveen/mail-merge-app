import pandas as pd
import smtplib
import time
import threading
import re
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

# need three files -> firstone is config file with email and password first line is email, second line is password,
#  second one is message template with subject and body (subject line starts with "Subject:") and body can have placeholders like {FirstName} that match column names in excel file, 
# third one is excel file with recipient emails and any personalization columns Email column must be named "Email", if you want to use placeholders in the message template, make sure the corresponding columns exist in the excel file.


# pip install pyinstaller -> this is for converting the .py file to .exe, run this command in terminal: pyinstaller --onefile mailmerge.py or pyinstaller --onefile --windowed mail_tool.py
class MailMergeApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Pro Mail Merge Tool + Live Preview")
        self.root.geometry("1000x850") # Widened to fit the preview side-by-side
        self.root.configure(bg="#f4f7f6")

        self.stop_requested = False
        self.is_paused = False
        self.pause_condition = threading.Condition()
        
        self.config_path = tk.StringVar(value="No file selected")
        self.msg_path = tk.StringVar(value="No file selected")
        self.excel_path = tk.StringVar(value="No file selected")

        vcmd = (self.root.register(self.validate_number), '%P')

        # --- MAIN LAYOUT (TWO COLUMNS) ---
        self.main_frame = tk.Frame(root, bg="#f4f7f6")
        self.main_frame.pack(fill="both", expand=True, padx=20, pady=20)

        # LEFT COLUMN: Controls
        self.left_col = tk.Frame(self.main_frame, bg="#f4f7f6")
        self.left_col.pack(side="left", fill="y", padx=(0, 20))

        tk.Label(self.left_col, text="Settings", font=("Segoe UI", 14, "bold"), bg="#f4f7f6").pack(anchor="w")
        self.create_file_section(self.left_col, "📁 Config File", self.config_path, self.get_config, "#3498db")
        self.create_file_section(self.left_col, "📄 Message (.txt)", self.msg_path, self.get_msg, "#3498db")
        self.create_file_section(self.left_col, "📊 Recipients (.xlsx)", self.excel_path, self.get_excel, "#3498db")

        tk.Label(self.left_col, text="Delay (seconds):", bg="#f4f7f6").pack(pady=(15, 0), anchor="w")
        self.delay_entry = tk.Entry(self.left_col, font=("Segoe UI", 12), width=10, validate="key", validatecommand=vcmd)
        self.delay_entry.insert(0, "60")
        self.delay_entry.pack(pady=5, anchor="w")

        self.send_btn = tk.Button(self.left_col, text="🚀 START", bg="#27ae60", fg="white", font=("Segoe UI", 10, "bold"), width=20, command=self.start_thread)
        self.send_btn.pack(pady=10)
        
        self.pause_btn = tk.Button(self.left_col, text="⏸ PAUSE", bg="#f39c12", fg="white", font=("Segoe UI", 10, "bold"), width=20, command=self.toggle_pause, state=tk.DISABLED)
        self.pause_btn.pack(pady=5)

        self.stop_btn = tk.Button(self.left_col, text="🛑 STOP", bg="#c0392b", fg="white", font=("Segoe UI", 10, "bold"), width=20, command=self.stop_process, state=tk.DISABLED)
        self.stop_btn.pack(pady=5)

        # RIGHT COLUMN: Live Preview & Log
        self.right_col = tk.Frame(self.main_frame, bg="#f4f7f6")
        self.right_col.pack(side="right", fill="both", expand=True)

        tk.Label(self.right_col, text="Live Email Preview (Styled)", font=("Segoe UI", 12, "bold"), bg="#f4f7f6", fg="#2c3e50").pack(anchor="w")
        self.preview_area = tk.Text(self.right_col, height=12, font=("Segoe UI", 11), bg="white", padx=10, pady=10)
        self.preview_area.pack(fill="x", pady=(0, 20))
        
        # Define styles for the preview window
        self.preview_area.tag_configure("bold", font=("Segoe UI", 11, "bold"))
        self.preview_area.tag_configure("highlight", background="yellow", foreground="black", font=("Segoe UI", 11, "bold"))

        tk.Label(self.right_col, text="Activity Log", font=("Segoe UI", 10, "bold"), bg="#f4f7f6").pack(anchor="w")
        self.log_area = scrolledtext.ScrolledText(self.right_col, height=15, font=("Consolas", 9))
        self.log_area.pack(fill="both", expand=True)

    def update_preview(self, raw_text):
        """Simulates HTML rendering in the Tkinter text box"""
        self.preview_area.config(state="normal")
        self.preview_area.delete("1.0", tk.END)
        
        # Temporary processing to show styles in the UI
        segments = re.split(r'(\*.*?\*|==.*?==)', raw_text)
        for seg in segments:
            if seg.startswith('*') and seg.endswith('*'):
                self.preview_area.insert(tk.END, seg[1:-1], "bold")
            elif seg.startswith('==') and seg.endswith('=='):
                self.preview_area.insert(tk.END, seg[2:-2], "highlight")
            else:
                self.preview_area.insert(tk.END, seg)
        self.preview_area.config(state="disabled")

    def process_to_html(self, text):
        """Converts shorthand to actual HTML for the email body"""
        text = re.sub(r'\*(.*?)\*', r'<b>\1</b>', text)
        highlight_style = 'background-color: #FFFF00; color: #000000; font-weight: bold; padding: 2px;'
        text = re.sub(r'==(.*?)==', f'<span style="{highlight_style}">\\1</span>', text)
        return text.replace('\n', '<br>')

    def validate_number(self, P): return P.isdigit() or P == ""
    
    def create_file_section(self, parent, title, var, command, color):
        frame = tk.Frame(parent, bg="#f4f7f6")
        frame.pack(pady=8, anchor="w")
        tk.Button(frame, text=title, command=command, bg=color, fg="white", width=25).pack()
        tk.Label(frame, textvariable=var, font=("Arial", 7), bg="#f4f7f6", fg="#7f8c8d").pack()

    def get_config(self): self.config_path.set(filedialog.askopenfilename() or "No file selected")
    def get_msg(self): 
        path = filedialog.askopenfilename()
        if path:
            self.msg_path.set(path)
            with open(path, 'r') as f:
                content = "\n".join(f.read().split('\n')[1:]) # Skip subject for preview
                self.update_preview(content)

    def get_excel(self): self.excel_path.set(filedialog.askopenfilename() or "No file selected")

    def toggle_pause(self):
        with self.pause_condition:
            self.is_paused = not self.is_paused
            self.pause_btn.config(text="▶ RESUME" if self.is_paused else "⏸ PAUSE")
            if not self.is_paused: self.pause_condition.notify_all()

    def log(self, message):
        self.log_area.insert(tk.END, f"[{time.strftime('%H:%M:%S')}] {message}\n")
        self.log_area.see(tk.END)

    def stop_process(self):
        self.stop_requested = True
        self.is_paused = False
        with self.pause_condition: self.pause_condition.notify_all()

    def start_thread(self):
        if "No file" in [self.config_path.get(), self.msg_path.get(), self.excel_path.get()]:
            messagebox.showwarning("Warning", "Select all files.")
            return
        self.stop_requested = False
        self.is_paused = False
        self.send_btn.config(state=tk.DISABLED)
        self.stop_btn.config(state=tk.NORMAL)
        self.pause_btn.config(state=tk.NORMAL)
        threading.Thread(target=self.send_mails, daemon=True).start()

    def send_mails(self):
        try:
            with open(self.config_path.get(), 'r') as f:
                creds = [l.strip() for l in f.readlines()]
            sender_email, password = creds[0], creds[1]

            with open(self.msg_path.get(), 'r') as f:
                content = f.read()
                subject = content.split('\n')[0].replace('Subject:', '').strip()
                raw_body = "\n".join(content.split('\n')[1:]).strip()

            df = pd.read_excel(self.excel_path.get())
            server = smtplib.SMTP("smtp.gmail.com", 587)
            server.starttls()
            server.login(sender_email, password)

            for index, row in df.iterrows():
                with self.pause_condition:
                    while self.is_paused: self.pause_condition.wait()
                if self.stop_requested: break

                # Personalize and Show in Preview
                personal_body = raw_body
                if "{" in raw_body:
                    try: personal_body = raw_body.format(**row.to_dict())
                    except: pass
                
                # Update UI Preview on every email to show current recipient's data
                self.root.after(0, self.update_preview, personal_body)
                
                final_html = self.process_to_html(personal_body)
                msg = MIMEMultipart()
                msg['From'], msg['To'], msg['Subject'] = sender_email, row['Email'], subject
                msg.attach(MIMEText(final_html, 'html'))
                
                server.send_message(msg)
                self.log(f"✅ Sent: {row['Email']}")

                if index < len(df) - 1:
                    for _ in range(int(self.delay_entry.get())):
                        if self.stop_requested: break
                        with self.pause_condition:
                            while self.is_paused: self.pause_condition.wait()
                        time.sleep(1)

            server.quit()
        except Exception as e:
            self.log(f"❌ Error: {e}")
        finally:
            self.send_btn.config(state=tk.NORMAL)
            self.stop_btn.config(state=tk.DISABLED)
            self.pause_btn.config(state=tk.DISABLED)

if __name__ == "__main__":
    root = tk.Tk()
    app = MailMergeApp(root)
    root.mainloop()
