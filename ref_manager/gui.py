"""
Tkinter-based GUI for docx-reference-manager.
Provides a standalone graphical interface for analyzing and reordering
references in .docx documents. Compatible with WPS Office workflow.
"""

import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

from .analyzer import CitationAnalyzer
from .reorder import ReferenceReorderer


class RefManagerApp:
    """Main application window."""

    TITLE = "Docx Reference Manager"
    MIN_W, MIN_H = 700, 550

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(self.TITLE)
        self.root.minsize(self.MIN_W, self.MIN_H)
        self.root.geometry("800x600")

        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.status_text = tk.StringVar(value="Ready")
        self.ref_heading = tk.StringVar(value="参考文献")

        self._build_ui()

    def _build_ui(self):
        # --- Top frame: file selection ---
        file_frame = ttk.LabelFrame(
            self.root, text="File Selection", padding=10
        )
        file_frame.pack(fill=tk.X, padx=10, pady=(10, 5))

        ttk.Label(file_frame, text="Input .docx:").grid(
            row=0, column=0, sticky=tk.W, pady=2
        )
        ttk.Entry(
            file_frame, textvariable=self.input_path, width=55
        ).grid(row=0, column=1, padx=5, pady=2)
        ttk.Button(
            file_frame, text="Browse...", command=self._browse_input
        ).grid(row=0, column=2, pady=2)

        ttk.Label(file_frame, text="Output .docx:").grid(
            row=1, column=0, sticky=tk.W, pady=2
        )
        ttk.Entry(
            file_frame, textvariable=self.output_path, width=55
        ).grid(row=1, column=1, padx=5, pady=2)
        ttk.Button(
            file_frame, text="Browse...", command=self._browse_output
        ).grid(row=1, column=2, pady=2)

        # --- Options frame ---
        opt_frame = ttk.LabelFrame(
            self.root, text="Options", padding=10
        )
        opt_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(opt_frame, text="Reference heading:").grid(
            row=0, column=0, sticky=tk.W
        )
        heading_combo = ttk.Combobox(
            opt_frame,
            textvariable=self.ref_heading,
            values=["参考文献", "References", "REFERENCES", "Bibliography"],
            width=20,
        )
        heading_combo.grid(row=0, column=1, padx=5, sticky=tk.W)
        ttk.Label(
            opt_frame,
            text="(heading text that marks the start of the reference list)",
            foreground="gray",
        ).grid(row=0, column=2, sticky=tk.W)

        # --- Action buttons ---
        btn_frame = ttk.Frame(self.root, padding=5)
        btn_frame.pack(fill=tk.X, padx=10)

        self.btn_analyze = ttk.Button(
            btn_frame, text="Analyze Citations",
            command=self._run_analyze,
        )
        self.btn_analyze.pack(side=tk.LEFT, padx=5)

        self.btn_reorder = ttk.Button(
            btn_frame, text="Reorder References",
            command=self._run_reorder,
        )
        self.btn_reorder.pack(side=tk.LEFT, padx=5)

        self.progress = ttk.Progressbar(
            btn_frame, mode="indeterminate", length=150
        )
        self.progress.pack(side=tk.RIGHT, padx=5)

        # --- Output area ---
        out_frame = ttk.LabelFrame(
            self.root, text="Output", padding=5
        )
        out_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(5, 5))

        self.output_area = scrolledtext.ScrolledText(
            out_frame, wrap=tk.WORD, font=("Consolas", 10)
        )
        self.output_area.pack(fill=tk.BOTH, expand=True)

        # --- Status bar ---
        status_bar = ttk.Label(
            self.root,
            textvariable=self.status_text,
            relief=tk.SUNKEN,
            anchor=tk.W,
            padding=3,
        )
        status_bar.pack(fill=tk.X, padx=10, pady=(0, 10))

    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Select input .docx file",
            filetypes=[("Word Documents", "*.docx"), ("All files", "*.*")],
        )
        if path:
            self.input_path.set(path)
            if not self.output_path.get():
                base, ext = os.path.splitext(path)
                self.output_path.set(f"{base}_reordered{ext}")

    def _browse_output(self):
        path = filedialog.asksaveasfilename(
            title="Save output .docx file",
            defaultextension=".docx",
            filetypes=[("Word Documents", "*.docx")],
        )
        if path:
            self.output_path.set(path)

    def _get_headings(self):
        h = self.ref_heading.get().strip()
        return [h] if h else None

    def _set_busy(self, busy: bool):
        state = "disabled" if busy else "normal"
        self.btn_analyze.config(state=state)
        self.btn_reorder.config(state=state)
        if busy:
            self.progress.start(10)
        else:
            self.progress.stop()

    def _log(self, text: str):
        self.output_area.insert(tk.END, text + "\n")
        self.output_area.see(tk.END)

    def _clear_log(self):
        self.output_area.delete("1.0", tk.END)

    def _run_analyze(self):
        path = self.input_path.get().strip()
        if not path:
            messagebox.showwarning("Warning", "Please select an input file.")
            return

        self._clear_log()
        self._set_busy(True)
        self.status_text.set("Analyzing...")

        def task():
            try:
                analyzer = CitationAnalyzer(
                    ref_headings=self._get_headings()
                )
                report = analyzer.analyze_file(path)
                self.root.after(0, lambda: self._log(report.to_text()))
                self.root.after(
                    0, lambda: self.status_text.set("Analysis complete")
                )
            except Exception as e:
                self.root.after(
                    0, lambda: messagebox.showerror("Error", str(e))
                )
                self.root.after(
                    0, lambda: self.status_text.set(f"Error: {e}")
                )
            finally:
                self.root.after(0, lambda: self._set_busy(False))

        threading.Thread(target=task, daemon=True).start()

    def _run_reorder(self):
        inp = self.input_path.get().strip()
        out = self.output_path.get().strip()
        if not inp:
            messagebox.showwarning("Warning", "Please select an input file.")
            return
        if not out:
            base, ext = os.path.splitext(inp)
            out = f"{base}_reordered{ext}"
            self.output_path.set(out)

        self._clear_log()
        self._set_busy(True)
        self.status_text.set("Reordering references...")

        def task():
            try:
                reorderer = ReferenceReorderer(
                    ref_headings=self._get_headings()
                )
                result = reorderer.reorder(inp, out)

                self.root.after(0, lambda: self._log(
                    f"Reordering complete!\n"
                    f"  Citations updated:    {result.citations_updated}\n"
                    f"  References reordered: {result.refs_reordered}\n"
                ))

                if result.uncited_refs:
                    self.root.after(0, lambda: self._log(
                        f"  Uncited refs (appended): "
                        f"{result.uncited_refs}\n"
                    ))

                self.root.after(0, lambda: self._log(
                    f"\nMapping (old -> new):"
                ))
                for old, new in sorted(result.old_to_new.items()):
                    self.root.after(0, lambda o=old, n=new: self._log(
                        f"  [{o}] -> [{n}]"
                    ))

                self.root.after(0, lambda: self._log(
                    f"\nSaved to: {out}"
                ))
                self.root.after(
                    0, lambda: self.status_text.set(f"Saved to: {out}")
                )
            except Exception as e:
                self.root.after(
                    0, lambda: messagebox.showerror("Error", str(e))
                )
                self.root.after(
                    0, lambda: self.status_text.set(f"Error: {e}")
                )
            finally:
                self.root.after(0, lambda: self._set_busy(False))

        threading.Thread(target=task, daemon=True).start()


def launch_gui():
    """Entry point to launch the GUI."""
    root = tk.Tk()
    RefManagerApp(root)
    root.mainloop()


if __name__ == "__main__":
    launch_gui()
