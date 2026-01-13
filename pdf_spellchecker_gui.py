import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import os
import sys
from pdf_spellchecker import process_paths, get_tool_status, create_user_dict_template

class App:
    def __init__(self, root):
        self.root = root
        root.title("PDF Spellchecker GUI")

        frm = tk.Frame(root)
        frm.pack(padx=10, pady=10, fill='x')
        # allow middle column to expand so status label and entries stretch
        frm.grid_columnconfigure(1, weight=1)
        frm.grid_columnconfigure(0, weight=0)
        frm.grid_columnconfigure(2, weight=0)

        tk.Label(frm, text="Files:").grid(row=0, column=0, sticky='w')
        self.files_var = tk.StringVar()
        tk.Entry(frm, textvariable=self.files_var, width=60).grid(row=0, column=1, sticky='we')
        tk.Button(frm, text="Select", command=self.select_files).grid(row=0, column=2)

        tk.Label(frm, text="User dict:").grid(row=1, column=0, sticky='w')
        # Default user_dict is user_dict.txt next to the exe/script
        if getattr(sys, 'frozen', False):
            _base = os.path.dirname(sys.executable)
        else:
            _base = os.path.dirname(os.path.abspath(__file__))
        _default_user_dict = os.path.join(_base, 'user_dict.txt')

        # 자동 템플릿 생성: user_dict.txt가 없으면 템플릿 파일을 생성합니다.
        created_template = False
        if not os.path.exists(_default_user_dict):
            try:
                created_template = create_user_dict_template(_default_user_dict)
            except Exception:
                created_template = False

        self.user_var = tk.StringVar(value=_default_user_dict)
        tk.Entry(frm, textvariable=self.user_var, width=60).grid(row=1, column=1, sticky='we')
        tk.Button(frm, text="Select", command=self.select_user).grid(row=1, column=2)
        # 도움말/상태 라벨 (유저 사전 정보)
        hint_text = '기본: exe 위치의 user_dict.txt 사용'
        if created_template:
            hint_text += ' (템플릿 생성됨)'
        self.user_hint_label = tk.Label(frm, text=hint_text, fg='gray', font=('Segoe UI', 8))
        self.user_hint_label.grid(row=2, column=1, columnspan=2, sticky='w', pady=(2,4))

        # trace로 사용자가 경로를 바꾸면 힌트 업데이트
        def _update_user_hint(*args):
            path = self.user_var.get()
            if path and os.path.exists(path):
                self.user_hint_label.config(text=f'사용자 사전: {os.path.basename(path)} (사용됨)', fg='darkgreen')
            else:
                self.user_hint_label.config(text=hint_text, fg='gray')
        self.user_var.trace_add('write', _update_user_hint)

        tk.Label(frm, text="Output CSV:").grid(row=3, column=0, sticky='w')
        self.out_var = tk.StringVar(value="results.csv")
        tk.Entry(frm, textvariable=self.out_var, width=60).grid(row=3, column=1, sticky='we')
        tk.Button(frm, text="Browse", command=self.select_out).grid(row=3, column=2)

        self.run_btn = tk.Button(frm, text="Run", command=self.run)
        self.run_btn.grid(row=4, column=1)

        # Tool status label and info button
        # Tool status label and info button
        status = get_tool_status()
        status_text = []
        if status.get('ko'):
            status_text.append('한국어 문법: LanguageTool 사용 가능')
        else:
            if status.get('hanspell'):
                status_text.append('한국어 문법: LanguageTool 미지원 — hanspell로 대체')
            else:
                status_text.append('한국어 문법: LanguageTool 미지원 — hanspell 미설치')
        if status.get('en'):
            status_text.append('영어: LanguageTool 사용 가능')
        else:
            status_text.append('영어: LanguageTool 미지원')
        # Choose color/palette based on availability
        both_ok = status.get('ko') and status.get('en')
        any_ok = status.get('ko') or status.get('en')
        if both_ok:
            fg = 'darkgreen'
            bg = '#e6ffea'
        elif any_ok:
            fg = 'darkorange'
            bg = '#fff8e1'
        else:
            fg = 'darkred'
            bg = '#ffecec'
        self.status_label = tk.Label(
            frm,
            text=' | '.join(status_text),
            fg=fg,
            bg=bg,
            font=('Segoe UI', 10, 'bold'),
            relief='groove',
            bd=1,
            padx=6,
            pady=4,
            wraplength=700,
            anchor='w',
            justify='left'
        )
        self.status_label.grid(row=5, column=0, columnspan=2, sticky='we', pady=(8,6))
        self.info_btn = tk.Button(frm, text='Tool Info', command=self.show_tool_info)
        self.info_btn.grid(row=5, column=2, sticky='e', padx=(6,0))

        self.log = scrolledtext.ScrolledText(root, height=15)
        self.log.pack(padx=10, pady=10, fill='both', expand=True)

    def log_msg(self, msg: str):
        self.log.insert(tk.END, msg + '\n')
        self.log.see(tk.END)
        self.log.update()

    def show_tool_info(self):
        status = get_tool_status()
        lines = []
        if status.get('ko'):
            lines.append('한국어 문법 검사는 LanguageTool을 사용합니다.')
        else:
            if status.get('hanspell'):
                lines.append('LanguageTool의 한국어 지원이 없으므로 hanspell(네이버 맞춤법)으로 대체합니다.')
            else:
                lines.append('LanguageTool의 한국어 지원이 없고 hanspell도 설치되어 있지 않습니다. 한국어 검사는 제한됩니다.')
        if status.get('en'):
            lines.append('영어 문법 검사는 LanguageTool (en-US)을 사용합니다.')
        else:
            lines.append('영어 문법 검사가 비활성화되어 있습니다.')
        lines.append('\n권장: 한국어 문법 검사를 강화하려면 LanguageTool이 ko를 지원하는 환경(자바 및 해당 언어팩 설치) 또는 별도 API/규칙을 추가하세요.')
        messagebox.showinfo('Tool 정보', '\n'.join(lines))
    def select_files(self):
        f = filedialog.askopenfilenames(title="Select PDF files", filetypes=[('PDF files', '*.pdf'), ('All files','*.*')])
        if f:
            self.files_var.set(';'.join(f))

    def select_user(self):
        f = filedialog.askopenfilename(title="Select user dict (one word per line)", filetypes=[('Text files','*.txt'), ('All files','*.*')])
        if f:
            self.user_var.set(f)

    def select_out(self):
        f = filedialog.asksaveasfilename(title="Output CSV", defaultextension='.csv', filetypes=[('CSV','*.csv')])
        if f:
            self.out_var.set(f)

    def run(self):
        files = self.files_var.get().split(';') if self.files_var.get() else []
        files = [f for f in files if f]
        if not files:
            messagebox.showwarning('No files', 'Please select at least one file to process.')
            return
        out = self.out_var.get() or 'results.csv'
        user = self.user_var.get() or None

        # If user dict path is specified but does not exist, warn and ask to continue without it
        if user and not os.path.exists(user):
            ret = messagebox.askyesno('User dictionary not found', f'User dict not found at:\n{user}\n\nContinue without user dictionary?')
            if not ret:
                return
            user = None

        # Check only PDFs
        non_pdf = [f for f in files if os.path.splitext(f)[1].lower() != '.pdf']
        if non_pdf:
            messagebox.showwarning('Only PDFs supported', f'Only PDF files are supported. Please select PDF files only.\nSkipped: {"; ".join(non_pdf)}')
            return

        # Disable UI
        self.run_btn.config(state='disabled')
        self.log_msg('Starting...')

        def worker():
            try:
                process_paths(files, user, out, logger=self.log_msg)
                self.log_msg('Done.')
                messagebox.showinfo('Done', f'Output saved to {out}')
            except Exception as e:
                self.log_msg(f'Error: {e}')
                messagebox.showerror('Error', str(e))
            finally:
                self.run_btn.config(state='normal')

        t = threading.Thread(target=worker, daemon=True)
        t.start()

if __name__ == '__main__':
    root = tk.Tk()
    app = App(root)
    root.mainloop()
