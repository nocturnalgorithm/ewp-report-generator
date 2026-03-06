# Test Report Generator (Python + Word)

This is a small desktop app (Tkinter) that:

- Lets you select a Word `.docx` template with placeholders (e.g. `{{TEST_NAME}}`).
- Prompts you to fill in values for each placeholder.
- Generates a new `.docx` test report with the placeholders replaced.

## Setup

1. Create and activate a virtual environment (optional but recommended).
2. Install dependencies:

```bash
pip install -r requirements.txt
```

3. Run the app:

```bash
python main.py
```

## Template format

- Use a regular Word `.docx` document.
- Wherever you want dynamic data to appear, insert placeholders like `{{FIELD_NAME}}`.
- The app will scan the template for all `{{...}}` placeholders and build a simple form so the user can provide values.
