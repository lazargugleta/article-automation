"""
Simple GUI for Prompt Pipeline
"""

import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
import os

import prompt_pipeline as pp


class PromptPipelineGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Prompt Pipeline (Simple)")
        self.root.geometry("1200x1050")

        self.wb = None
        self.rows = []
        self._claude_auto_after = None
        self._gemini_auto_after = None
        self._review_running = False
        self._review_started_at = None
        self._review_tick_after = None

        self.company_var = tk.StringVar(value="chat4data")
        self.author_var = tk.StringVar(value="Lazar")
        self.row_var = tk.StringVar()
        self.min_words_var = tk.StringVar(value="1500")
        self.max_words_var = tk.StringVar(value="3000")
        self.guideline_file_var = tk.StringVar()
        self.run_gemini_var = tk.BooleanVar(value=False)
        self.openrouter_api_key_var = tk.StringVar(
            value=(os.getenv("OPENROUTER_API_KEY") or pp.OPENROUTER_API_KEY)
        )
        self.openrouter_model_var = tk.StringVar(value=pp.OPENROUTER_DEFAULT_MODEL)
        self.status_var = tk.StringVar(value="Ready.")

        self._build_ui()
        pp.ensure_all_claude_project_instruction_files()
        self._load_workbook()
        self._refresh_rows()

    def _build_ui(self):
        container = ttk.Frame(self.root)
        container.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        frm = ttk.Frame(self.canvas, padding=12)
        canvas_window = self.canvas.create_window((0, 0), window=frm, anchor="nw")

        def _on_frame_configure(_event):
            self.canvas.configure(scrollregion=self.canvas.bbox("all"))

        def _on_canvas_configure(event):
            self.canvas.itemconfigure(canvas_window, width=event.width)

        def _is_text_like(widget):
            return isinstance(widget, (tk.Text, tk.Listbox))

        def _on_mousewheel(event):
            widget = event.widget
            if _is_text_like(widget):
                return
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            return "break"

        frm.bind("<Configure>", _on_frame_configure)
        self.canvas.bind("<Configure>", _on_canvas_configure)
        self.root.bind_all("<MouseWheel>", _on_mousewheel)

        row = 0
        ttk.Label(frm, text="Company").grid(row=row, column=0, sticky="w")
        company_cb = ttk.Combobox(
            frm, textvariable=self.company_var, values=["octoparse", "chat4data"], width=20
        )
        company_cb.grid(row=row, column=1, sticky="w", padx=8)
        company_cb.bind("<<ComboboxSelected>>", lambda e: self._refresh_rows())

        ttk.Label(frm, text="Author Filter").grid(row=row, column=2, sticky="w")
        ttk.Entry(frm, textvariable=self.author_var, width=20).grid(
            row=row, column=3, sticky="w", padx=8
        )
        ttk.Button(frm, text="Load Rows", command=self._refresh_rows).grid(
            row=row, column=4, sticky="w"
        )

        row += 1
        ttk.Label(frm, text="Row").grid(row=row, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(frm, textvariable=self.row_var, width=10).grid(
            row=row, column=1, sticky="w", padx=8, pady=(8, 0)
        )

        ttk.Label(frm, text="Min Words").grid(row=row, column=2, sticky="w", pady=(8, 0))
        ttk.Entry(frm, textvariable=self.min_words_var, width=10).grid(
            row=row, column=3, sticky="w", padx=8, pady=(8, 0)
        )

        ttk.Label(frm, text="Max Words").grid(row=row, column=4, sticky="w", pady=(8, 0))
        ttk.Entry(frm, textvariable=self.max_words_var, width=10).grid(
            row=row, column=5, sticky="w", padx=8, pady=(8, 0)
        )

        row += 1
        ttk.Label(frm, text="Rows").grid(row=row, column=0, sticky="nw", pady=(8, 0))
        self.rows_list = tk.Listbox(frm, height=8, width=80)
        self.rows_list.grid(row=row, column=1, columnspan=5, sticky="we", padx=8, pady=(8, 0))
        self.rows_list.bind("<<ListboxSelect>>", self._on_row_select)

        row += 1
        ttk.Label(frm, text="Generated Gemini Prompt (Outline)").grid(
            row=row, column=0, sticky="nw", pady=(12, 0)
        )
        self.claude_prompt_text = self._create_scrolled_text(
            frm, row=row, column=1, columnspan=5, height=10, width=80, pady=(12, 0)
        )
        row += 1
        ttk.Button(frm, text="Generate Gemini Outline Prompt", command=self._generate_gemini_prompt).grid(
            row=row, column=1, sticky="w", padx=(8, 6), pady=(6, 0)
        )
        ttk.Button(frm, text="Copy Gemini Outline", command=self._copy_claude_prompt).grid(
            row=row, column=1, sticky="w", padx=(150, 0), pady=(6, 0)
        )

        row += 1
        ttk.Label(frm, text="Gemini Outline").grid(
            row=row, column=0, sticky="nw", pady=(12, 0)
        )
        self.guideline_text = self._create_scrolled_text(
            frm, row=row, column=1, columnspan=5, height=12, width=80, pady=(12, 0)
        )
        self.guideline_text.bind("<<Modified>>", self._on_guideline_modified)

        row += 1
        ttk.Label(frm, text="Generated Claude Prompt (Full Article)").grid(
            row=row, column=0, sticky="nw", pady=(12, 0)
        )
        self.gemini_prompt_text = self._create_scrolled_text(
            frm, row=row, column=1, columnspan=5, height=10, width=80, pady=(12, 0)
        )
        row += 1
        ttk.Button(frm, text="Generate Claude Full-Article Prompt", command=self._generate_claude_prompt).grid(
            row=row, column=1, sticky="w", padx=(8, 6), pady=(6, 0)
        )
        ttk.Button(frm, text="Copy Claude Full Prompt", command=self._copy_gemini_prompt).grid(
            row=row, column=1, sticky="w", padx=(150, 0), pady=(6, 0)
        )

        row += 1
        ttk.Label(frm, text="Guideline File").grid(row=row, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(frm, textvariable=self.guideline_file_var, width=60).grid(
            row=row, column=1, columnspan=3, sticky="we", padx=8, pady=(8, 0)
        )
        ttk.Button(frm, text="Browse", command=self._browse_guideline).grid(
            row=row, column=4, sticky="w", pady=(8, 0)
        )
        ttk.Button(frm, text="Load File", command=self._load_guideline_file).grid(
            row=row, column=5, sticky="w", pady=(8, 0)
        )

        row += 1
        ttk.Checkbutton(frm, text="Run Gemini CLI", variable=self.run_gemini_var).grid(
            row=row, column=1, sticky="w", pady=(10, 0)
        )
        ttk.Button(frm, text="Run Gemini CLI", command=self._run_gemini).grid(
            row=row, column=2, sticky="w", pady=(10, 0)
        )

        row += 1
        ttk.Label(frm, text="OpenRouter API Key").grid(row=row, column=0, sticky="w", pady=(12, 0))
        ttk.Entry(frm, textvariable=self.openrouter_api_key_var, show="*", width=60).grid(
            row=row, column=1, columnspan=3, sticky="we", padx=8, pady=(12, 0)
        )
        ttk.Label(frm, text="Model").grid(row=row, column=4, sticky="w", pady=(12, 0))
        ttk.Entry(frm, textvariable=self.openrouter_model_var, width=26).grid(
            row=row, column=5, sticky="w", pady=(12, 0)
        )

        row += 1
        ttk.Label(frm, text="Article Text (Paste Full Draft)").grid(
            row=row, column=0, sticky="nw", pady=(12, 0)
        )
        self.article_text = self._create_scrolled_text(
            frm, row=row, column=1, columnspan=5, height=12, width=80, pady=(12, 0)
        )

        row += 1
        self.check_review_btn = ttk.Button(
            frm, text="Check Article Guidelines", command=self._check_article_guidelines
        )
        self.check_review_btn.grid(
            row=row, column=1, sticky="w", padx=(8, 6), pady=(6, 0)
        )
        self.review_progress = ttk.Progressbar(frm, mode="indeterminate", length=260)
        self.review_progress.grid(row=row, column=2, sticky="w", padx=(8, 0), pady=(6, 0))

        row += 1
        ttk.Label(frm, text="Guideline Review Output").grid(
            row=row, column=0, sticky="nw", pady=(12, 0)
        )
        self.review_text = self._create_scrolled_text(
            frm, row=row, column=1, columnspan=5, height=12, width=80, pady=(12, 0)
        )

        row += 1
        ttk.Button(frm, text="Copy Review", command=self._copy_review_output).grid(
            row=row, column=1, sticky="w", padx=(8, 6), pady=(6, 0)
        )

        row += 1
        ttk.Label(frm, textvariable=self.status_var).grid(
            row=row, column=0, columnspan=6, sticky="w", pady=(12, 0)
        )

        frm.columnconfigure(1, weight=1)
        frm.columnconfigure(2, weight=0)
        frm.columnconfigure(3, weight=0)

    def _set_status(self, msg):
        self.root.after(0, lambda: self.status_var.set(msg))

    def _create_scrolled_text(self, parent, row, column, columnspan, height, width, pady=(0, 0)):
        frame = ttk.Frame(parent)
        frame.grid(row=row, column=column, columnspan=columnspan, sticky="nsew", padx=8, pady=pady)
        text = tk.Text(frame, height=height, width=width, wrap="word")
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=scrollbar.set)
        text.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        return text

    def _set_text_widget(self, widget, content):
        def _apply():
            widget.delete("1.0", tk.END)
            widget.insert("1.0", content)

        self.root.after(0, _apply)

    def _start_review_progress(self):
        if self._review_running:
            return
        self._review_running = True
        self._review_started_at = datetime.now()

        def _start():
            self.check_review_btn.configure(state="disabled")
            self.review_progress.start(10)

        self.root.after(0, _start)
        self._tick_review_progress()

    def _tick_review_progress(self):
        if not self._review_running:
            return
        elapsed = int((datetime.now() - self._review_started_at).total_seconds())
        self._set_status(f"Checking article against guidelines via OpenRouter... {elapsed}s elapsed")
        self._review_tick_after = self.root.after(1000, self._tick_review_progress)

    def _stop_review_progress(self):
        self._review_running = False
        if self._review_tick_after:
            self.root.after_cancel(self._review_tick_after)
            self._review_tick_after = None

        def _stop():
            self.review_progress.stop()
            self.check_review_btn.configure(state="normal")

        self.root.after(0, _stop)

    def _load_workbook(self):
        try:
            self.wb = pp.load_excel()
        except SystemExit:
            self.wb = None
            messagebox.showerror("Error", "Excel file not found.")

    def _refresh_rows(self):
        if not self.wb:
            self._load_workbook()
            if not self.wb:
                return
        company_key = self.company_var.get()
        instructions_path = pp.ensure_claude_project_instructions_file(company_key)
        author = self.author_var.get().strip()
        rows = pp.get_rows_for_company(self.wb, company_key, author_filter=author or None)
        if not rows:
            rows = pp.get_rows_for_company(self.wb, company_key)
        self.rows = rows
        self.rows_list.delete(0, tk.END)
        for r in rows:
            label = f"{r['row_num']:>4} | {r['primary_keyword'][:60]}"
            self.rows_list.insert(tk.END, label)
        self._set_status(f"Loaded {len(rows)} rows. Claude instructions: {instructions_path}")

    def _on_row_select(self, event):
        if not self.rows_list.curselection():
            return
        idx = self.rows_list.curselection()[0]
        if idx < len(self.rows):
            self.row_var.set(str(self.rows[idx]["row_num"]))
            if self._claude_auto_after:
                self.root.after_cancel(self._claude_auto_after)
            self._claude_auto_after = self.root.after(200, self._auto_generate_gemini_prompt)

    def _browse_guideline(self):
        path = filedialog.askopenfilename(
            title="Select Claude guideline file",
            filetypes=[("Text files", "*.txt *.md"), ("All files", "*.*")],
        )
        if path:
            self.guideline_file_var.set(path)

    def _load_guideline_file(self):
        path = self.guideline_file_var.get().strip()
        if not path:
            messagebox.showwarning("Missing file", "Please select a guideline file.")
            return
        text = pp.read_guideline_from_file(path)
        if text:
            self.guideline_text.delete("1.0", tk.END)
            self.guideline_text.insert("1.0", text)
            self._set_status("Guideline loaded.")
            self._auto_generate_claude_prompt()

    def _run_pipeline(self):
        t = threading.Thread(target=self._run_pipeline_worker, daemon=True)
        t.start()

    def _gather_common_inputs(self):
        if not self.wb:
            self._set_status("Workbook not loaded.")
            return None
        company_key = self.company_var.get()
        row_str = self.row_var.get().strip()
        if not row_str.isdigit():
            self._set_status("Invalid row number.")
            return None
        selected_row = int(row_str)

        data = None
        for row in self.rows:
            if row["row_num"] == selected_row:
                data = row
                break
        if not data:
            all_rows = pp.get_rows_for_company(self.wb, company_key)
            for row in all_rows:
                if row["row_num"] == selected_row:
                    data = row
                    break
        if not data:
            self._set_status("Row not found.")
            return None

        try:
            min_words = int(self.min_words_var.get())
            max_words = int(self.max_words_var.get())
        except ValueError:
            self._set_status("Invalid min/max words.")
            return None

        ws = self.wb[pp.COMPANIES[company_key]["sheet"]]
        topic_data = pp.build_topic_data(ws, selected_row)

        values = pp.build_prompt_values(
            topic_data,
            company_key,
            min_words=min_words,
            max_words=max_words,
        )

        slug = pp.slugify(topic_data["primary_keyword"])
        date_str = datetime.now().strftime("%Y-%m-%d")
        base_name = f"{company_key}_{slug}_{date_str}"

        return {
            "company_key": company_key,
            "data": data,
            "values": values,
            "base_name": base_name,
        }

    def _generate_claude_prompt(self):
        t = threading.Thread(
            target=self._generate_claude_prompt_worker, kwargs={"save_file": True}, daemon=True
        )
        t.start()

    def _generate_claude_prompt_worker(self, save_file=True):
        info = self._gather_common_inputs()
        if not info:
            return
        values = info["values"]
        base_name = info["base_name"]
        guideline_text = self.guideline_text.get("1.0", tk.END).strip()
        if not guideline_text:
            self._set_status("Paste the Gemini outline first.")
            return

        values["structure_guideline"] = guideline_text
        claude_prompt = pp.GEMINI_DRAFT_PROMPT.format(**values)
        self._set_text_widget(self.gemini_prompt_text, claude_prompt)

        if save_file:
            claude_path = os.path.join(pp.OUTPUT_DIR, f"{base_name}_claude_article_prompt.txt")
            pp.save_text(claude_path, claude_prompt)
            self._set_status(f"Saved Claude article prompt: {claude_path}")
        else:
            self._set_status("Claude article prompt updated.")

    def _generate_gemini_prompt(self):
        t = threading.Thread(target=self._generate_gemini_prompt_worker, kwargs={"save_file": True}, daemon=True)
        t.start()

    def _generate_gemini_prompt_worker(self, save_file=True):
        info = self._gather_common_inputs()
        if not info:
            return
        values = info["values"]
        base_name = info["base_name"]
        gemini_prompt = pp.CLAUDE_STRUCTURE_PROMPT.format(**values)
        self._set_text_widget(self.claude_prompt_text, gemini_prompt)
        if save_file:
            gemini_path = os.path.join(pp.OUTPUT_DIR, f"{base_name}_gemini_outline_prompt.txt")
            pp.save_text(gemini_path, gemini_prompt)
            self._set_status(f"Saved Gemini outline prompt: {gemini_path}")
        else:
            self._set_status("Gemini outline prompt updated.")

    def _run_gemini(self):
        t = threading.Thread(target=self._run_gemini_worker, daemon=True)
        t.start()

    def _run_gemini_worker(self):
        info = self._gather_common_inputs()
        if not info:
            return
        base_name = info["base_name"]

        gemini_prompt = self.claude_prompt_text.get("1.0", tk.END).strip()
        if not gemini_prompt:
            self._set_status("Generate the Gemini outline prompt first.")
            return

        if not self.run_gemini_var.get():
            self._set_status("Enable 'Run Gemini CLI' to execute.")
            return

        self._set_status("Sending to Gemini CLI...")
        outline = pp.call_gemini(gemini_prompt)
        if outline:
            outline_path = os.path.join(pp.OUTPUT_DIR, f"{base_name}_gemini_outline.md")
            pp.save_text(outline_path, outline)
            self._set_status(f"Saved Gemini outline: {outline_path}")
        else:
            self._set_status("Gemini CLI failed or returned empty output.")

    def _copy_claude_prompt(self):
        text = self.claude_prompt_text.get("1.0", tk.END).strip()
        if not text:
            self._set_status("Gemini outline prompt is empty.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self._set_status("Gemini outline prompt copied to clipboard.")

    def _copy_gemini_prompt(self):
        text = self.gemini_prompt_text.get("1.0", tk.END).strip()
        if not text:
            self._set_status("Claude full-article prompt is empty.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self._set_status("Claude full-article prompt copied to clipboard.")

    def _copy_review_output(self):
        text = self.review_text.get("1.0", tk.END).strip()
        if not text:
            self._set_status("Review output is empty.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self._set_status("Review output copied to clipboard.")

    def _optional_topic_context(self):
        if not self.wb:
            return ""
        row_str = self.row_var.get().strip()
        if not row_str.isdigit():
            return ""
        row_num = int(row_str)
        company_key = self.company_var.get()
        if company_key not in pp.COMPANIES:
            return ""
        ws = self.wb[pp.COMPANIES[company_key]["sheet"]]
        topic_data = pp.build_topic_data(ws, row_num)
        if not topic_data.get("primary_keyword"):
            return ""
        return (
            f"Company: {pp.COMPANIES[company_key]['name']}\n"
            f"Primary Keyword: {topic_data.get('primary_keyword', '')}\n"
            f"Secondary Keywords:\n{topic_data.get('secondary_keywords', '')}\n"
            f"Search Intent(s):\n{topic_data.get('search_intents', '')}\n"
            f"Brief:\n{topic_data.get('brief', '')}\n"
            f"Notes:\n{topic_data.get('notes', '')}"
        ).strip()

    def _check_article_guidelines(self):
        t = threading.Thread(target=self._check_article_guidelines_worker, daemon=True)
        t.start()

    def _check_article_guidelines_worker(self):
        article = self.article_text.get("1.0", tk.END).strip()
        if not article:
            self._set_status("Paste the full article text first.")
            return
        api_key = self.openrouter_api_key_var.get().strip() or pp.OPENROUTER_API_KEY
        if not api_key:
            self._set_status("OpenRouter API key is required.")
            return
        model = self.openrouter_model_var.get().strip() or pp.OPENROUTER_DEFAULT_MODEL
        context_note = self._optional_topic_context()

        self._start_review_progress()
        try:
            review, error = pp.call_openrouter_review(
                article_text=article,
                api_key=api_key,
                model=model,
                context_note=context_note,
            )
            if error:
                self._set_status(error)
                return
            self._set_text_widget(self.review_text, review)

            stamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
            out_path = os.path.join(pp.OUTPUT_DIR, f"article_review_{stamp}.md")
            pp.save_text(out_path, review)
            self._set_status(f"Review completed and saved: {out_path}")
        finally:
            self._stop_review_progress()

    def _on_guideline_modified(self, event):
        if not self.guideline_text.edit_modified():
            return
        self.guideline_text.edit_modified(False)
        if self._gemini_auto_after:
            self.root.after_cancel(self._gemini_auto_after)
        self._gemini_auto_after = self.root.after(400, self._auto_generate_claude_prompt)

    def _auto_generate_gemini_prompt(self):
        self._gemini_auto_after = None
        t = threading.Thread(
            target=self._generate_gemini_prompt_worker, kwargs={"save_file": True}, daemon=True
        )
        t.start()

    def _auto_generate_claude_prompt(self):
        self._claude_auto_after = None
        t = threading.Thread(
            target=self._generate_claude_prompt_worker, kwargs={"save_file": True}, daemon=True
        )
        t.start()


def main():
    root = tk.Tk()
    PromptPipelineGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
