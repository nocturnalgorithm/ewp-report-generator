import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox

from docx import Document
from docx.shared import Inches, Cm


PLACEHOLDER_PATTERN = re.compile(r"\{\{([^}]+)\}\}")
APP_VERSION = "v1.0.0"


class PlaceholderForm(tk.Toplevel):
    def __init__(self, master, placeholders, on_submit):
        super().__init__(master)
        self.title("Fill in report data")
        self.resizable(False, False)

        self._entries = {}
        self._on_submit = on_submit

        info_label = tk.Label(
            self,
            text="Enter values for each placeholder found in the template:",
            anchor="w",
            justify="left",
        )
        info_label.grid(row=0, column=0, columnspan=2, padx=10, pady=(10, 5), sticky="w")

        for row_idx, name in enumerate(placeholders, start=1):
            label = tk.Label(self, text=name + ":", anchor="w")
            label.grid(row=row_idx, column=0, padx=(10, 5), pady=2, sticky="w")

            # Special handling for image placeholder: show a path entry + Browse button.
            if name == "Test image":
                field_frame = tk.Frame(self)
                field_frame.grid(row=row_idx, column=1, padx=(0, 10), pady=2, sticky="w")

                entry = tk.Entry(field_frame, width=30)
                entry.pack(side="left", fill="x", expand=True)

                browse_btn = tk.Button(
                    field_frame,
                    text="Browse...",
                    command=lambda e=entry: self._browse_image_file(e),
                )
                browse_btn.pack(side="left", padx=(4, 0))
            else:
                entry = tk.Entry(self, width=40)
                entry.grid(row=row_idx, column=1, padx=(0, 10), pady=2, sticky="w")

            self._entries[name] = entry

        button_frame = tk.Frame(self)
        button_frame.grid(
            row=len(placeholders) + 1,
            column=0,
            columnspan=2,
            padx=10,
            pady=(10, 10),
            sticky="e",
        )

        cancel_btn = tk.Button(button_frame, text="Cancel", command=self.destroy)
        cancel_btn.pack(side="right", padx=(0, 5))

        ok_btn = tk.Button(button_frame, text="Generate", command=self._handle_submit)
        ok_btn.pack(side="right")

        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self.destroy)

    def _handle_submit(self):
        values = {name: entry.get() for name, entry in self._entries.items()}
        if self._on_submit:
            self._on_submit(values)
        self.destroy()

    @staticmethod
    def _browse_image_file(entry: tk.Entry) -> None:
        path = filedialog.askopenfilename(
            title="Select image for {{Test image}}",
            filetypes=[
                ("Image files", "*.png;*.jpg;*.jpeg;*.bmp;*.gif"),
                ("All files", "*.*"),
            ],
        )
        if not path:
            return

        entry.delete(0, tk.END)
        entry.insert(0, path)


class ReportGeneratorApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("EWP Report Generator")
        self.root.geometry("450x200")
        self.root.resizable(False, False)

        # Try to set custom window and taskbar icons.
        try:
            # Window icon (uses the PNG while the app is running)
            icon_image = tk.PhotoImage(file="ewp icon.png")
            self.root.iconphoto(True, icon_image)
        except Exception:
            pass

        try:
            # Taskbar icon (Windows prefers .ico files)
            self.root.iconbitmap("ewp icon.ico")
        except Exception:
            pass

        self.template_path_var = tk.StringVar(value="No template selected")

        self._build_ui()

    def _build_ui(self) -> None:
        padding = {"padx": 12, "pady": 8}

        title_label = tk.Label(
            self.root,
            text="EWP Report Generator",
            font=("Segoe UI", 14, "bold"),
        )
        title_label.pack(pady=(16, 4))

        desc_label = tk.Label(self.root, text=f"Version {APP_VERSION}", justify="center")
        desc_label.pack(pady=(0, 8))

        btn_frame = tk.Frame(self.root)
        btn_frame.pack(pady=4)

        select_btn = tk.Button(
            btn_frame,
            text="Select Template and Generate Report",
            command=self._on_select_template_clicked,
            width=35,
        )
        select_btn.pack(**padding)

        template_label = tk.Label(
            self.root,
            textvariable=self.template_path_var,
            anchor="w",
            justify="left",
            wraplength=420,
            fg="gray25",
        )
        template_label.pack(padx=12, pady=(4, 8), anchor="w")

    def _on_select_template_clicked(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Select Word template (.docx)",
            filetypes=[("Word Documents", "*.docx")],
        )
        if not file_path:
            return

        self.template_path_var.set(file_path)

        try:
            document = Document(file_path)
        except Exception as exc:
            messagebox.showerror("Error", f"Could not open template:\n{exc}")
            return

        placeholders = self._find_placeholders(document)
        if not placeholders:
            messagebox.showinfo(
                "No placeholders found",
                "No placeholders like {{FIELD_NAME}} were found in the template.",
            )
            return

        PlaceholderForm(self.root, placeholders, on_submit=lambda values: self._generate_report(document, values))

    def _find_placeholders(self, document: Document) -> list[str]:
        # Collect placeholders in the order they first appear in the document.
        seen: set[str] = set()
        ordered: list[str] = []

        def _record_matches(text: str) -> None:
            nonlocal seen, ordered
            for match in PLACEHOLDER_PATTERN.findall(text):
                name = match.strip()
                if name and name not in seen:
                    seen.add(name)
                    ordered.append(name)

        # 1) Headers and footers for each section (including first/even page variants)
        for section in document.sections:
            containers = [
                section.header,
                section.first_page_header,
                section.even_page_header,
                section.footer,
                section.first_page_footer,
                section.even_page_footer,
            ]

            for container in containers:
                if container is None:
                    continue

                for paragraph in container.paragraphs:
                    _record_matches(paragraph.text)

                for table in container.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            _record_matches(cell.text)

        # 2) Body content (paragraphs and tables) in document order
        for paragraph in document.paragraphs:
            _record_matches(paragraph.text)

        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    _record_matches(cell.text)

        return ordered

    def _generate_report(self, document: Document, values: dict[str, str]) -> None:
        image_path = values.get("Test image") or ""

        def handle_paragraph(paragraph) -> None:
            # If this paragraph contains the image placeholder, insert the image
            # instead of the literal path. We assume {{Test image}} is on its
            # own or at least can be cleared and replaced by an inline image.
            nonlocal image_path

            if image_path and paragraph.runs:
                full_text = "".join(run.text for run in paragraph.runs)
                if "{{Test image}}" in full_text:
                    # Clear existing text
                    for run in paragraph.runs:
                        run.text = ""
                    try:
                        run = paragraph.add_run()
                        run.add_picture(image_path, width=Cm(12))
                    except Exception as exc:
                        messagebox.showerror("Error", f"Could not insert image:\n{exc}")
                    return

            # Fallback to normal text replacement for all other placeholders
            self._replace_in_paragraph(paragraph, values)

        # Body paragraphs
        for paragraph in document.paragraphs:
            handle_paragraph(paragraph)

        # Body tables
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        handle_paragraph(paragraph)

        # Headers and footers (all sections, including first/even page variants)
        for section in document.sections:
            containers = [
                section.header,
                section.first_page_header,
                section.even_page_header,
                section.footer,
                section.first_page_footer,
                section.even_page_footer,
            ]

            for container in containers:
                if container is None:
                    continue

                for paragraph in container.paragraphs:
                    handle_paragraph(paragraph)

                for table in container.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for paragraph in cell.paragraphs:
                                handle_paragraph(paragraph)

        default_name = "test_report.docx"
        if self.template_path_var.get() and os.path.isfile(self.template_path_var.get()):
            base_name = os.path.splitext(os.path.basename(self.template_path_var.get()))[0]
            default_name = f"{base_name}_filled.docx"

        save_path = filedialog.asksaveasfilename(
            title="Save generated report",
            defaultextension=".docx",
            filetypes=[("Word Documents", "*.docx")],
            initialfile=default_name,
        )

        if not save_path:
            return

        try:
            document.save(save_path)
        except Exception as exc:
            messagebox.showerror("Error", f"Could not save report:\n{exc}")
            return

        messagebox.showinfo("Success", f"Report generated successfully:\n{save_path}")

    @staticmethod
    def _replace_in_paragraph(paragraph, values: dict[str, str]) -> None:
        # Replace placeholders across the full paragraph text while trying to
        # preserve existing run-level formatting (fonts, bold, etc.).
        if not paragraph.runs:
            return

        original_text = "".join(run.text for run in paragraph.runs)
        if not original_text:
            return

        new_text = original_text
        for key, val in values.items():
            # Skip the special image placeholder here; it is handled separately
            # when generating the report so that an actual image is inserted.
            if key == "Test image":
                continue

            placeholder = "{{" + key + "}}"
            if placeholder in new_text:
                new_text = new_text.replace(placeholder, val)

        # No change, nothing to do.
        if new_text == original_text:
            return

        # Distribute the new text back across the existing runs so that we keep
        # their formatting as much as possible.
        idx = 0
        total_runs = len(paragraph.runs)

        for i, run in enumerate(paragraph.runs):
            if idx >= len(new_text):
                run.text = ""
                continue

            # Let the last run take the remainder to avoid truncation.
            if i == total_runs - 1:
                run.text = new_text[idx:]
            else:
                length = len(run.text)
                run.text = new_text[idx : idx + length]
                idx += length


def main() -> None:
    root = tk.Tk()
    app = ReportGeneratorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

