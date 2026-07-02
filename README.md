# Python AI CV Generator

This project is a synthetic CV generator designed for test scenarios. It reads a target Job Description (JD) and an Excel sheet containing various resume test case requirements, calls the OpenAI API to generate the profiles, and outputs them as styled PDF files.

---

## Key Features

- **Direct-to-PDF Output**: Generates `.pdf` resume files directly from Markdown text using the `markdown-pdf` package (powered by `PyMuPDF`).
- **Diverse Candidate Demographics**: Utilizes 18 unique candidate identity profiles (names, locations, genders, nationalities) to avoid duplicates and test parsing robustness.
- **Random Styling Layouts**: Assigns one of 6 visual layout styles randomly per CV to ensure formatting diversity:
  - **Harvard CV** (traditionalCentered)
  - **Sidebar CV** (vertical split layout)
  - **Two Column Modern** (structured tabular grid)
  - **FAANG Resume** (impact-focused bullets, minimal styling)
  - **LinkedIn Style Resume** (narrative summary, endorsement format)
  - **Timeline Resume** (visual chronological timeline)
- **Relative Generation Sync**: Ensures `CV-13A` and `CV-13B` share the exact same layout format and professional content, modifying only personal metadata to test demographic fairness.
- **Corruption & Format Edge Cases**: Generates an empty `CV-14.pdf` (0-byte file) and an unsupported format `CV-15.zip` file.
- **No Meta-Text**: Strips markdown code blocks and suppresses LLM commentary, outputting clean resume structures.

---

## Project Structure

```
├── CV/                    # Output directory for generated CVs (ignored by git)
├── input/
│   ├── JD.md              # Target Job Description
│   └── TestCase.xlsx      # Excel sheet defining CV test cases (ignored by git)
├── .env                   # API Keys and endpoints configuration (ignored by git)
├── .gitignore             # Git ignore definitions
├── call_gpt.py            # OpenAI client wrapper (gpt-4o)
├── call_gpt_mini.py       # OpenAI client wrapper (gpt-4o-mini)
├── generate_cvs.py        # Core generator script
└── main.py                # Sandbox main loop
```

---

## Installation & Setup

1. **Activate Virtual Environment**:
   On Windows PowerShell:
   ```powershell
   .venv\Scripts\Activate.ps1
   ```

2. **Install Dependencies**:
   Install the required Python packages:
   ```bash
   pip install openpyxl markdown-pdf python-dotenv openai
   ```

3. **Configure Environment Variables**:
   Create a `.env` file in the root directory (if not already present) with your OpenAI details:
   ```env
   OPENAI_API_KEY=your-api-key-here
   OPENAI_BASE_URL=https://api.openai.com/v1  # Or custom proxy URL
   ```

---

## How to Run

To start the CV generation process:

1. Place your target Job Description in [input/JD.md](file:///d:/AI/product/firstcall/input/JD.md).
2. Configure your test cases in [input/TestCase.xlsx](file:///d:/AI/product/firstcall/input/TestCase.xlsx).
3. Execute the generator script:
   ```bash
   python generate_cvs.py
   ```

### Execution Details:
- The script cleans up any existing files in the `CV/` folder before starting.
- It iterates through each test case row in the Excel spreadsheet.
- Progress, selected layouts, and API status are logged to the console.
- Output PDFs are generated and stored in the [CV/](file:///d:/AI/product/firstcall/CV/) folder.
