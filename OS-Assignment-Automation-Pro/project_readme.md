# OS Assignment Automation Pro

An automated Windows-based assignment generation tool built using PowerShell and Batch scripting. The tool reads configuration parameters, loads topic-specific question banks, and populates formatted university `.docx` cover/template documents to streamline assignment creation.

---

## Project Structure

```text
OS-Assignment-Automation-Pro/
├── Start.bat                                  # Primary launcher script (entry point)
├── run.bat                                    # Execution helper / runner script
├── config.txt                                 # Configuration settings & parameters
├── Main.ps1                                   # Core PowerShell automation & document processing logic
├── Questions/                                 # Input question banks organized by subject
│   ├── Information_Security.txt
│   └── Operating_Systems.txt
├── Templates/                                 # Word (.docx) document templates
│   ├── 01_Formal_University_Cover.docx
│   ├── 02_Modern_Minimal_Cover.docx
│   └── IIUI_Cover_Page_Template.docx
└── README.md                                  # Project documentation & setup instructions
```

---

## Prerequisites

* **Operating System:** Windows 10 / Windows 11
* **PowerShell:** Windows PowerShell 5.1 or PowerShell 7+
* **Microsoft Word (if applicable):** Required if `Main.ps1` uses Word COM automation to edit/export `.docx` templates
* **Execution Policy:** Ensure local script execution is permitted (`Start.bat` handles bypassing execution policy automatically if configured, or run `Set-ExecutionPolicy RemoteSigned -Scope CurrentUser`)

---

## How to Run

1. **Extract the Archive:** Unzip `OS-Assignment-Automation-Pro-Complete.zip` to a local folder on your PC.
2. **Configure Settings:** Open `config.txt` in any text editor and review or update your desired parameters (e.g., student details, default template, output path, or API/generation settings).
3. **Verify Question Banks:** Check the `.txt` files inside the `Questions/` directory (`Operating_Systems.txt`, `Information_Security.txt`) or add new questions as needed.
4. **Launch the Tool:** Double-click `Start.bat` (or run `run.bat` from Command Prompt / PowerShell) to start the automation workflow.
5. **View Output:** Follow the on-screen prompts in the terminal; generated assignment documents will be saved to your configured output directory.

---

## Operating Systems Concepts Applied

* **Process & Script Execution:** Uses Windows Batch (`Start.bat` / `run.bat`) to spawn and configure child PowerShell (`Main.ps1`) processes with appropriate execution flags.
* **File System & I/O Management:** Dynamically reads structured configuration files (`config.txt`), parses plain-text question banks (`Questions/*.txt`), and manipulates binary/XML-based `.docx` templates (`Templates/*.docx`).
* **Environment & Configuration Handling:** Decouples runtime settings from core script logic using external configuration files for maintainability and portability.
* **Automation & Workflow Scheduling:** Eliminates repetitive manual formatting tasks through deterministic CLI-driven task automation.

---

## Author / Course Info

* **Course:** Operating Systems Lab
* **Project:** OS Assignment Automation Pro
---

## v2: Lab Report Mode (menu option L)

Turns a lab manual (`.docx` with `Task 1:`, `Task 2:` ... sections) into a finished lab report.

1. Put the lab manual in the `Labs/` folder (`Lab_11.docx` is included as an example).
2. Run `Start.bat`, press `L`, choose the lab, template and format.
3. For every task the tool:
   - runs the lab's commands (only read-only commands on a built-in safe list; anything else is skipped and marked "run it yourself")
   - opens a real console window, runs the command in it and captures that window as a PNG
   - asks the AI for a short observation from the real output, and answers the discussion questions
   - builds the document with a heading, the command, the screenshot, and the answer for each task
4. Evidence is saved in `Assignments/<lab>_<time>_files/`: PNG screenshots, the text output of each command, and the registry backup (`RegistryBackup.reg`).

Notes
- `reg export` is always written into the evidence folder, because `C:\` needs administrator rights.
- The lab text loses a backslash in `...\Uninstall*`; the parser corrects it to `...\Uninstall\*`.
- Window tasks (for example opening Registry Editor) cannot be captured automatically: take them with Win + Shift + S.
- If a real screen capture fails, an image drawn from the real command output is used instead, and its caption says it is not a screen capture.
- The command output is sent to the AI provider when AI is on. Choose "n" to leave the observations blank.
- Put the API key in an environment variable instead of `config.txt`: `setx GEMINI_API_KEY "your-key"`, then open `Start.bat` in a new window.
- Default Gemini model is now `gemini-3.6-flash`. Change `GEMINI_MODEL` in `config.txt` if Google retires it.
