from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

from word2md.converter import convert_docx_to_markdown


def launch_gui() -> int:
    root = tk.Tk()
    root.title("Word to Markdown")
    root.resizable(False, False)

    input_var = tk.StringVar()
    output_var = tk.StringVar()
    export_media_var = tk.BooleanVar(value=False)
    media_var = tk.StringVar()

    def choose_input() -> None:
        filename = filedialog.askopenfilename(
            title="Select Word file",
            filetypes=[("Word Document", "*.docx"), ("All Files", "*.*")],
        )
        if not filename:
            return

        src = Path(filename)
        input_var.set(str(src))
        if not output_var.get():
            output_var.set(str(src.with_suffix(".md")))
        if not media_var.get():
            media_var.set(str(src.parent / "media"))

    def choose_output() -> None:
        filename = filedialog.asksaveasfilename(
            title="Save Markdown As",
            defaultextension=".md",
            filetypes=[("Markdown", "*.md"), ("All Files", "*.*")],
        )
        if filename:
            output_var.set(filename)

    def choose_media_dir() -> None:
        dirname = filedialog.askdirectory(title="Select media output directory")
        if dirname:
            media_var.set(dirname)

    def toggle_media_state(*_: object) -> None:
        state = "normal" if export_media_var.get() else "disabled"
        media_entry.configure(state=state)
        media_btn.configure(state=state)

    def run_convert() -> None:
        input_path = Path(input_var.get().strip())
        output_path = Path(output_var.get().strip()) if output_var.get().strip() else None

        if not input_path:
            messagebox.showerror("Error", "Please select a .docx file.")
            return
        if not input_path.exists():
            messagebox.showerror("Error", f"Input file not found:\n{input_path}")
            return
        if input_path.suffix.lower() != ".docx":
            messagebox.showerror("Error", "Only .docx files are supported.")
            return
        if output_path is None:
            messagebox.showerror("Error", "Please choose output markdown path.")
            return

        if output_path.exists():
            overwrite = messagebox.askyesno(
                "Overwrite",
                f"Output file exists:\n{output_path}\n\nOverwrite it?",
            )
            if not overwrite:
                return

        media_dir = media_var.get().strip() if export_media_var.get() else None

        try:
            result = convert_docx_to_markdown(input_path, output_path, media_dir)
            messagebox.showinfo("Done", f"Converted successfully:\n{result}")
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("Conversion Failed", str(exc))

    frame = tk.Frame(root, padx=12, pady=10)
    frame.grid(row=0, column=0)

    tk.Label(frame, text="Input (.docx)").grid(row=0, column=0, sticky="w")
    tk.Entry(frame, width=52, textvariable=input_var).grid(row=1, column=0, padx=(0, 6))
    tk.Button(frame, text="Browse", width=10, command=choose_input).grid(row=1, column=1)

    tk.Label(frame, text="Output (.md)").grid(row=2, column=0, pady=(10, 0), sticky="w")
    tk.Entry(frame, width=52, textvariable=output_var).grid(row=3, column=0, padx=(0, 6))
    tk.Button(frame, text="Save As", width=10, command=choose_output).grid(row=3, column=1)

    tk.Checkbutton(frame, text="Export images", variable=export_media_var).grid(row=4, column=0, pady=(10, 0), sticky="w")
    media_entry = tk.Entry(frame, width=52, textvariable=media_var, state="disabled")
    media_entry.grid(row=5, column=0, padx=(0, 6))
    media_btn = tk.Button(frame, text="Folder", width=10, command=choose_media_dir, state="disabled")
    media_btn.grid(row=5, column=1)

    export_media_var.trace_add("write", toggle_media_state)

    tk.Button(frame, text="Convert", width=14, command=run_convert).grid(row=6, column=0, pady=(14, 0), sticky="w")
    tk.Button(frame, text="Close", width=10, command=root.destroy).grid(row=6, column=1, pady=(14, 0))

    root.mainloop()
    return 0

