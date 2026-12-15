# ==============================================================================
# Main.ps1 - Operating Systems Project: Automated Assignment Utility
# (v2: added Lab Report Mode - safe command runner, real screenshots, per-task AI answers)
# OS Concepts Demonstrated:
#   1. Process Management & Child Process Creation (Start-Process / Python Bridge)
#   2. Thread/Job Concurrency (PowerShell Background Jobs for Parallel AI Queries)
#   3. Synchronization & Mutual Exclusion (System.Threading.Mutex for Critical Sections)
#   4. File System I/O, IPC via Temp JSON/Pipes, & Resource/Memory Monitoring
# ==============================================================================

$ErrorActionPreference = "Stop"
$RootDir        = Split-Path -Parent $MyInvocation.MyCommand.Path
$TemplatesDir   = Join-Path $RootDir "Templates"
$QuestionsDir   = Join-Path $RootDir "Questions"
$AssignmentsDir = Join-Path $RootDir "Assignments"
$ReportsDir     = Join-Path $RootDir "Reports"
$LogsDir        = Join-Path $RootDir "Logs"
$LabsDir        = Join-Path $RootDir "Labs"
$ToolsDir       = Join-Path $RootDir "Tools"
$ConfigPath     = Join-Path $RootDir "config.txt"
$LogFile        = Join-Path $LogsDir "app.log"
$ReportCsv      = Join-Path $ReportsDir "report.csv"

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# ------------------------------------------------------------------------------
# OS CONCEPT 1: SYNCHRONIZATION & MUTUAL EXCLUSION (System.Threading.Mutex)
# Protects shared resources (app.log and report.csv) from race conditions
# ------------------------------------------------------------------------------
$Global:AppMutex = New-Object System.Threading.Mutex($false, "Global\UniAssignOS_CriticalSection_Mutex")

function Write-SafeLog {
    param(
        [string]$Message,
        [string]$Level = "INFO"
    )
    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    $pidTag = "PID:$PID"
    $line = "[$ts] [$pidTag] [$Level] $Message"

    $acquired = $false
    try {
        $acquired = $Global:AppMutex.WaitOne(3000)
        Add-Content -Path $LogFile -Value $line -Encoding UTF8
    }
    finally {
        if ($acquired) { $Global:AppMutex.ReleaseMutex() }
    }

    switch ($Level) {
        "ERROR" { Write-Host $line -ForegroundColor Red }
        "WARN"  { Write-Host $line -ForegroundColor Yellow }
        "OK"    { Write-Host $line -ForegroundColor Green }
        "OS"    { Write-Host $line -ForegroundColor Cyan }
        default { Write-Host $line -ForegroundColor Gray }
    }
}

function Write-SafeReport {
    param(
        [string]$AssignmentName,
        [string]$Provider,
        [string]$Status,
        [string]$OutputFile,
        [string]$ExecMode
    )
    $acquired = $false
    try {
        $acquired = $Global:AppMutex.WaitOne(3000)
        if (-not (Test-Path $ReportCsv)) {
            "Date,Assignment Name,Provider Used,Execution Mode,Status,Output File Name" | Set-Content -Path $ReportCsv -Encoding UTF8
        }
        $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        $row = "`"$ts`",`"$AssignmentName`",`"$Provider`",`"$ExecMode`",`"$Status`",`"$OutputFile`""
        Add-Content -Path $ReportCsv -Value $row -Encoding UTF8
    }
    finally {
        if ($acquired) { $Global:AppMutex.ReleaseMutex() }
    }
}

# ------------------------------------------------------------------------------
# Configuration Loader & Saver (Multi-User Support)
# ------------------------------------------------------------------------------
function Normalize-Department {
    param([string]$Dept)
    $d = ($Dept -replace '^(Department\s+of\s+)+', 'Department of ').Trim()
    return $d
}

function Get-AppConfig {
    $cfg = @{
        UNIVERSITY_NAME   = "International Islamic University, Islamabad"
        DEPARTMENT        = "Department of Information Technology"
        LOGO_PATH         = ""
        STUDENT_NAME      = "Saad Qamar Alvi"
        REG_NO            = "005027/BSIT/F24"
        SEMESTER          = "5th Semester"
        INSTRUCTOR_NAME   = "Course Instructor"
        AI_PROVIDER       = "Ollama"
        GEMINI_API_KEY    = ""
        GEMINI_MODEL      = "gemini-3.6-flash"
        OLLAMA_URL        = "http://127.0.0.1:11434/api/generate"
        OLLAMA_MODEL      = "qwen3.5:4b"
        ANSWER_STYLE      = "Standard"
        MAX_PARALLEL_JOBS = "2"
        ENABLE_MUTEX_LOCK = "True"
        OUTPUT_FORMAT     = "docx"
    }
    if (Test-Path $ConfigPath) {
        foreach ($raw in Get-Content $ConfigPath -Encoding UTF8) {
            $line = $raw.Trim()
            if (-not $line -or $line.StartsWith("#") -or -not $line.Contains("=")) { continue }
            $parts = $line.Split("=", 2)
            $cfg[$parts[0].Trim()] = $parts[1].Trim().Trim('"').Trim("'")
        }
    }
    $cfg["DEPARTMENT"] = Normalize-Department $cfg["DEPARTMENT"]
    # The key is better kept in an environment variable (setx GEMINI_API_KEY "...") than in a file
    $cfg["_KEY_FROM_ENV"] = "0"
    if (-not $cfg["GEMINI_API_KEY"] -or $cfg["GEMINI_API_KEY"] -eq "PASTE_YOUR_GEMINI_API_KEY_HERE") {
        $envKey = [Environment]::GetEnvironmentVariable("GEMINI_API_KEY", "Process")
        if (-not $envKey) { $envKey = [Environment]::GetEnvironmentVariable("GEMINI_API_KEY", "User") }
        if ($envKey) { $cfg["GEMINI_API_KEY"] = $envKey.Trim(); $cfg["_KEY_FROM_ENV"] = "1" }
    }
    if ($cfg["OLLAMA_URL"] -match "://localhost:") {
        $cfg["OLLAMA_URL"] = $cfg["OLLAMA_URL"] -replace "://localhost:", "://127.0.0.1:"
    }
    return $cfg
}

function Save-AppConfig {
    param([hashtable]$Cfg)
    $Cfg["DEPARTMENT"] = Normalize-Department $Cfg["DEPARTMENT"]
    $content = @(
        "# ============================================================"
        "# MULTI-USER & OS AUTOMATION ENGINE CONFIGURATION (config.txt)"
        "# ============================================================"
        ""
        "# 1. UNIVERSITY & STUDENT PROFILE"
        "UNIVERSITY_NAME=$($Cfg['UNIVERSITY_NAME'])"
        "DEPARTMENT=$($Cfg['DEPARTMENT'])"
        "LOGO_PATH=$($Cfg['LOGO_PATH'])"
        "STUDENT_NAME=$($Cfg['STUDENT_NAME'])"
        "REG_NO=$($Cfg['REG_NO'])"
        "SEMESTER=$($Cfg['SEMESTER'])"
        "INSTRUCTOR_NAME=$($Cfg['INSTRUCTOR_NAME'])"
        ""
        "# 2. AI ENGINE CONFIGURATION (Ollama, Gemini, or Auto)"
        "AI_PROVIDER=$($Cfg['AI_PROVIDER'])"
        "GEMINI_API_KEY=$(if ($Cfg['_KEY_FROM_ENV'] -eq '1') { 'PASTE_YOUR_GEMINI_API_KEY_HERE' } else { $Cfg['GEMINI_API_KEY'] })"
        "GEMINI_MODEL=$($Cfg['GEMINI_MODEL'])"
        "OLLAMA_URL=$($Cfg['OLLAMA_URL'])"
        "OLLAMA_MODEL=$($Cfg['OLLAMA_MODEL'])"
        "ANSWER_STYLE=$($Cfg['ANSWER_STYLE'])"
        ""
        "# 3. OPERATING SYSTEMS & CONCURRENCY SETTINGS"
        "MAX_PARALLEL_JOBS=$($Cfg['MAX_PARALLEL_JOBS'])"
        "ENABLE_MUTEX_LOCK=$($Cfg['ENABLE_MUTEX_LOCK'])"
        "OUTPUT_FORMAT=$($Cfg['OUTPUT_FORMAT'])"
    )
    $content | Set-Content -Path $ConfigPath -Encoding UTF8
}

# ------------------------------------------------------------------------------
# Question Extraction (.txt, .docx, .pdf)
# ------------------------------------------------------------------------------
function Get-QuestionsFromFile {
    param([string]$FilePath)
    $ext = [System.IO.Path]::GetExtension($FilePath).ToLower()
    $rawLines = @()

    if ($ext -eq ".txt") {
        $rawLines = Get-Content -Path $FilePath -Encoding UTF8
    }
    elseif ($ext -in @(".docx", ".pdf")) {
        Write-SafeLog "Spawning child Python I/O parser process for $ext file..." "OS"
        $pyExtract = @"
import sys
path = sys.argv[1]
if path.lower().endswith('.docx'):
    from docx import Document
    d = Document(path)
    for p in d.paragraphs:
        if p.text.strip():
            print(p.text.strip())
elif path.lower().endswith('.pdf'):
    from pypdf import PdfReader
    r = PdfReader(path)
    for page in r.pages:
        for line in (page.extract_text() or '').splitlines():
            if line.strip():
                print(line.strip())
"@
        $tmpPy = Join-Path $env:TEMP "os_extract_q.py"
        $pyExtract | Set-Content -Path $tmpPy -Encoding UTF8
        $rawLines = & python $tmpPy $FilePath
        Remove-Item $tmpPy -Force -ErrorAction SilentlyContinue
        if (@($rawLines | Where-Object { $_ -match '^Task\s+\d+\s*[:\-]' }).Count -ge 2) {
            Write-SafeLog "This file looks like a lab manual (Task 1, Task 2...). Use menu option L (Lab Report Mode) to get commands, screenshots and one answer per task." "WARN"
        }
    }
    else {
        throw "Unsupported question file format: $ext"
    }

    $questions = New-Object System.Collections.Generic.List[string]
    $curr = ""
    foreach ($line in $rawLines) {
        $t = $line.Trim()
        if (-not $t) {
            if ($curr) { $questions.Add($curr.Trim()); $curr = "" }
        }
        elseif ($t -match '^(Q\d+[\.\:\)]|\d+[\.\:\)]|Question\s*\d+[\.\:\)])\s+') {
            if ($curr) { $questions.Add($curr.Trim()) }
            $curr = ($t -replace '^(Q\d+[\.\:\)]|\d+[\.\:\)]|Question\s*\d+[\.\:\)])\s+', '')
        }
        else {
            $curr = if ($curr) { "$curr $t" } else { $t }
        }
    }
    if ($curr) { $questions.Add($curr.Trim()) }
    return ,$questions.ToArray()
}

# ------------------------------------------------------------------------------
# AI Query Functions (Ollama & Gemini)
# ------------------------------------------------------------------------------
function Get-StyleInstruction {
    param([string]$Style)
    if ($Style -eq "Short")    { return "Target length: 60 to 90 words in one crisp paragraph." }
    if ($Style -eq "Detailed") { return "Target length: 220 to 280 words across 2 to 3 structured paragraphs with examples." }
    return "Target length: 120 to 150 words in clean university-level paragraphs."
}

function Invoke-OllamaAnswer {
    param([string]$Question, [hashtable]$Cfg)
    $url = $Cfg["OLLAMA_URL"]
    $baseUrl = $url -replace '/api/generate$', ''
    $tagsResp = Invoke-RestMethod -Uri "$baseUrl/api/tags" -Method Get -TimeoutSec 5
    $models = @($tagsResp.models | ForEach-Object { $_.name })
    if ($models.Count -eq 0) { throw "Ollama is running but has no models installed." }

    $target = $Cfg["OLLAMA_MODEL"]
    $chosen = $models[0]
    foreach ($m in $models) {
        if ($m -eq $target -or $m.StartsWith("${target}:")) { $chosen = $m; break }
    }

    $styleHint = Get-StyleInstruction $Cfg["ANSWER_STYLE"]
    $prompt = "You are a university student writing an academic assignment answer. $styleHint Do not use markdown asterisks (**) or hashtags (#).`n`nQuestion: $Question"
    $payload = @{
        model  = $chosen
        prompt = $prompt
        stream = $false
        think  = $false
    } | ConvertTo-Json -Depth 4

    $resp = Invoke-RestMethod -Uri $url -Method Post -Body ([System.Text.Encoding]::UTF8.GetBytes($payload)) -ContentType "application/json; charset=utf-8" -TimeoutSec 180
    $ans = if ($resp.response) { $resp.response } else { $resp.thinking }
    $ans = ($ans -replace '(?s)<think>.*?</think>', '' -replace '\*\*', '').Trim()
    if (-not $ans) { throw "Ollama returned empty text." }
    return $ans
}

function Invoke-GeminiAnswer {
    param([string]$Question, [hashtable]$Cfg)
    $key = $Cfg["GEMINI_API_KEY"]
    if (-not $key -or $key -eq "PASTE_YOUR_GEMINI_API_KEY_HERE") { throw "Gemini API key not configured." }
    $model = $Cfg["GEMINI_MODEL"]
    $uri = "https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=$key"
    $styleHint = Get-StyleInstruction $Cfg["ANSWER_STYLE"]
    $prompt = "You are a university student writing an academic assignment answer. $styleHint Do not use markdown asterisks (**) or hashtags (#).`n`nQuestion: $Question"
    $payload = @{ contents = @(@{ parts = @(@{ text = $prompt }) }) } | ConvertTo-Json -Depth 5

    for ($i = 1; $i -le 4; $i++) {
        try {
            $resp = Invoke-RestMethod -Uri $uri -Method Post -Body ([System.Text.Encoding]::UTF8.GetBytes($payload)) -ContentType "application/json; charset=utf-8" -TimeoutSec 60
            return ($resp.candidates[0].content.parts[0].text -replace '\*\*', '').Trim()
        }
        catch {
            if ($i -lt 4) { Start-Sleep -Seconds ($i * 2); continue }
            throw $_
        }
    }
}

# ------------------------------------------------------------------------------
# Document Builder (DOCX / PDF / TXT + Optional ZIP + Cover Logo & Layout)
# ------------------------------------------------------------------------------
function Build-AssignmentDocument {
    param(
        [string]$SubjectName,
        [array]$QAItems,
        [string]$TemplatePath,
        [string]$Format,
        [bool]$CreateZip,
        [hashtable]$Cfg,
        [string]$TitlePrefix = "Assignment"
    )
    $timestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")
    $datePretty = (Get-Date).ToString("MMMM dd, yyyy")
    $safeSubj = ($SubjectName -replace '[^\w\- ]', '' -replace '\s+', '_').Trim('_')
    if (-not $safeSubj) { $safeSubj = "Assignment" }
    $outName = "${safeSubj}_${timestamp}.${Format}"
    $outPath = Join-Path $AssignmentsDir $outName

    $jobData = @{
        subject       = $SubjectName
        title_prefix  = $TitlePrefix
        date_pretty   = $datePretty
        template_path = $TemplatePath
        output_path   = $outPath
        format        = $Format
        cfg           = $Cfg
        qa_items      = $QAItems
    }
    $jsonPath = Join-Path $env:TEMP "os_doc_job_$timestamp.json"
    $jobData | ConvertTo-Json -Depth 6 | Set-Content -Path $jsonPath -Encoding UTF8

    $pyBuilder = @'
import os, sys, json
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

with open(sys.argv[1], "r", encoding="utf-8-sig") as f:
    data = json.load(f)

cfg = data["cfg"]
subject = data["subject"]
date_pretty = data["date_pretty"]
tpl_path = data["template_path"]
out_path = data["output_path"]
fmt = data["format"]
qa_items = data["qa_items"]
title_prefix = data.get("title_prefix", "Assignment")
logo_path = (cfg.get("LOGO_PATH") or "").strip()

replacements = {
    "{{UNIVERSITY_NAME}}": cfg.get("UNIVERSITY_NAME", ""),
    "{{DEPARTMENT}}": cfg.get("DEPARTMENT", ""),
    "{{STUDENT_NAME}}": cfg.get("STUDENT_NAME", ""),
    "{{REG_NO}}": cfg.get("REG_NO", ""),
    "{{SEMESTER}}": cfg.get("SEMESTER", ""),
    "{{INSTRUCTOR_NAME}}": cfg.get("INSTRUCTOR_NAME", ""),
    "{{SUBJECT}}": subject,
    "{{DATE}}": date_pretty,
}

def replace_in_paragraphs(paragraphs):
    for p in paragraphs:
        txt = p.text
        if "{{LOGO}}" in txt:
            p.text = ""
            if logo_path and os.path.exists(logo_path):
                p.add_run().add_picture(logo_path, width=Inches(1.2))
            continue
        if any(k in txt for k in replacements):
            new_t = txt
            for k, v in replacements.items():
                new_t = new_t.replace(k, v)
            if p.runs:
                r0 = p.runs[0]
                fn, fs, b = r0.font.name, r0.font.size, r0.bold
                col = r0.font.color.rgb if r0.font.color else None
                for r in p.runs:
                    r.text = ""
                r0.text = new_t
                if fn: r0.font.name = fn
                if fs: r0.font.size = fs
                r0.bold = b
                if col: r0.font.color.rgb = col
            else:
                p.text = new_t

def add_footer(sec):
    footer = sec.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p.add_run("Page ")
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(10)
    fld1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instr = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fld2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fld3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    rp = p.add_run()
    rp.font.name = "Times New Roman"
    rp.font.size = Pt(10)
    rp._r.append(fld1); rp._r.append(instr); rp._r.append(fld2); rp._r.append(fld3)

if fmt in ("docx", "pdf"):
    if tpl_path and os.path.exists(tpl_path):
        doc = Document(tpl_path)
        replace_in_paragraphs(doc.paragraphs)
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    replace_in_paragraphs(cell.paragraphs)
        sec = doc.add_section()
        sec.different_first_page_header_footer = False
        add_footer(sec)
    else:
        doc = Document()
        if logo_path and os.path.exists(logo_path):
            lp = doc.add_paragraph()
            lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            lp.add_run().add_picture(logo_path, width=Inches(1.2))
        add_footer(doc.sections[0])

    hp = doc.add_paragraph()
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hp.paragraph_format.space_after = Pt(16)
    hr = hp.add_run(f"{title_prefix}: {subject}")
    hr.bold = True
    hr.font.name = "Times New Roman"
    hr.font.size = Pt(16)

    for idx, item in enumerate(qa_items, start=1):
        if item.get("lab"):
            if item.get("heading"):
                lh = doc.add_paragraph()
                lh.paragraph_format.space_before = Pt(14)
                lh.paragraph_format.space_after = Pt(4)
                lh.paragraph_format.keep_with_next = True
                lr = lh.add_run(item["heading"])
                lr.bold = True
                lr.font.name = "Times New Roman"
                lr.font.size = Pt(14)
            if item.get("command"):
                cp = doc.add_paragraph()
                cp.paragraph_format.space_after = Pt(4)
                cp.paragraph_format.keep_with_next = True
                cl = cp.add_run("Command: ")
                cl.bold = True
                cl.font.name = "Times New Roman"
                cl.font.size = Pt(12)
                cr = cp.add_run(item["command"])
                cr.font.name = "Consolas"
                cr.font.size = Pt(10.5)
            img = item.get("image") or ""
            if img and os.path.exists(img):
                ip = doc.add_paragraph()
                ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
                ip.paragraph_format.keep_with_next = True
                try:
                    from PIL import Image as PILImage
                    iw, ih = PILImage.open(img).size
                    too_tall = (6.0 * ih / iw) > 5.0
                except Exception:
                    too_tall = False
                if too_tall:
                    ip.add_run().add_picture(img, height=Inches(5.0))
                else:
                    ip.add_run().add_picture(img, width=Inches(6.0))
                if item.get("caption"):
                    capp = doc.add_paragraph()
                    capp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    capr = capp.add_run(item["caption"])
                    capr.italic = True
                    capr.font.size = Pt(9)
            elif item.get("note"):
                npar = doc.add_paragraph()
                nr = npar.add_run(item["note"])
                nr.italic = True
                nr.font.size = Pt(11)
            lans = item.get("answer", "")
            if lans == "__MANUAL_BLANK__":
                for _ in range(4):
                    bp = doc.add_paragraph()
                    bp.add_run("____________________________________________________________________").font.size = Pt(12)
            elif lans:
                lp2 = doc.add_paragraph()
                lp2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                lp2.paragraph_format.line_spacing = 1.15
                lp2.paragraph_format.space_after = Pt(12)
                lar = lp2.add_run(lans)
                lar.font.name = "Times New Roman"
                lar.font.size = Pt(12)
            continue
        qp = doc.add_paragraph()
        qp.paragraph_format.space_before = Pt(10)
        qp.paragraph_format.space_after = Pt(4)
        qp.paragraph_format.keep_with_next = True
        qr = qp.add_run(f"Q{idx}. {item['question']}")
        qr.bold = True
        qr.font.name = "Times New Roman"
        qr.font.size = Pt(14)

        ans = item["answer"]
        if ans == "__MANUAL_BLANK__":
            ap = doc.add_paragraph()
            ap.add_run("Answer: ____________________________________________________________").font.size = Pt(12)
            for _ in range(5):
                bp = doc.add_paragraph()
                bp.add_run("____________________________________________________________________").font.size = Pt(12)
        else:
            ap = doc.add_paragraph()
            ap.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            ap.paragraph_format.line_spacing = 1.15
            ap.paragraph_format.space_after = Pt(12)
            ar = ap.add_run(ans)
            ar.font.name = "Times New Roman"
            ar.font.size = Pt(12)

    if fmt == "docx":
        doc.save(out_path)
    else:
        tmp_docx = out_path + ".tmp.docx"
        doc.save(tmp_docx)
        ok = False
        try:
            from docx2pdf import convert
            convert(tmp_docx, out_path)
            ok = os.path.exists(out_path)
        except Exception:
            ok = False
        if os.path.exists(tmp_docx):
            os.remove(tmp_docx)
        if not ok:
            from reportlab.lib.pagesizes import A4
            from reportlab.platypus import SimpleDocTemplate, Paragraph
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
            pdf_doc = SimpleDocTemplate(out_path, pagesize=A4, rightMargin=54, leftMargin=54, topMargin=54, bottomMargin=54)
            styles = getSampleStyleSheet()
            ts = ParagraphStyle("TS", parent=styles["Heading1"], alignment=TA_CENTER, fontSize=16, spaceAfter=18)
            qs = ParagraphStyle("QS", parent=styles["Normal"], fontName="Times-Bold", fontSize=14, leading=18, spaceBefore=10, spaceAfter=4)
            as_ = ParagraphStyle("AS", parent=styles["Normal"], fontName="Times-Roman", fontSize=12, leading=16, alignment=TA_JUSTIFY, spaceAfter=12)
            story = [Paragraph(f"{title_prefix}: {subject}", ts)]
            for idx, item in enumerate(qa_items, start=1):
                story.append(Paragraph(f"Q{idx}. {item['question']}", qs))
                if item.get("lab") and item.get("image") and os.path.exists(item["image"]):
                    from reportlab.platypus import Image as RLImage
                    from reportlab.lib.utils import ImageReader
                    iw, ih = ImageReader(item["image"]).getSize()
                    story.append(RLImage(item["image"], width=420, height=420 * ih / iw))
                story.append(Paragraph(item["answer"] if item["answer"] != "__MANUAL_BLANK__" else "Answer: ________________________________________", as_))
            pdf_doc.build(story)
else:
    lines = [
        f"University: {cfg.get('UNIVERSITY_NAME', '')}",
        f"Student: {cfg.get('STUDENT_NAME', '')} ({cfg.get('REG_NO', '')})",
        f"Subject: {subject}",
        "=" * 55, ""
    ]
    for idx, item in enumerate(qa_items, start=1):
        lines.append(f"Q{idx}. {item['question']}")
        if item.get("lab") and item.get("image"):
            lines.append(f"[Screenshot file: {item['image']}]")
        lines.append("Answer: ________________________________________" if item["answer"] == "__MANUAL_BLANK__" else f"Answer: {item['answer']}")
        lines.append("")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
'@

    $tmpBuilderPy = Join-Path $env:TEMP "os_doc_builder_$timestamp.py"
    $pyBuilder | Set-Content -Path $tmpBuilderPy -Encoding UTF8

    Write-SafeLog "Spawning child process (python.exe) to render $Format document..." "OS"
    $proc = Start-Process -FilePath "python" -ArgumentList "`"$tmpBuilderPy`" `"$jsonPath`"" -Wait -NoNewWindow -PassThru
    Remove-Item $tmpBuilderPy, $jsonPath -Force -ErrorAction SilentlyContinue

    if ($proc.ExitCode -ne 0 -or -not (Test-Path $outPath)) {
        throw "Child document builder process failed (ExitCode: $($proc.ExitCode))."
    }

    if ($CreateZip) {
        $zipPath = Join-Path $AssignmentsDir "${safeSubj}_${timestamp}.zip"
        Compress-Archive -Path $outPath -DestinationPath $zipPath -Force
        Write-SafeLog "Bundled submission archive: $zipPath" "OK"
    }

    return $outPath
}

# ------------------------------------------------------------------------------
# OS CONCEPT 2: PARALLEL EXECUTION VIA BACKGROUND JOBS (Multithreading/IPC)
# ------------------------------------------------------------------------------
function Invoke-ParallelAIQueries {
    param(
        [array]$Questions,
        [hashtable]$Cfg
    )
    $maxJobs = [int]$Cfg["MAX_PARALLEL_JOBS"]
    if ($maxJobs -lt 1) { $maxJobs = 1 }
    $provider = $Cfg["AI_PROVIDER"]

    Write-SafeLog "Dispatching $($Questions.Count) questions across worker pool (MaxConcurrency = $maxJobs, Provider = $provider)..." "OS"

    $workerScript = {
        param($QText, $Idx, $ConfigHash)
        $style = $ConfigHash["ANSWER_STYLE"]
        $styleHint = if ($style -eq "Short") { "Target length: 60 to 90 words in one crisp paragraph." }
                     elseif ($style -eq "Detailed") { "Target length: 220 to 280 words across 2 to 3 structured paragraphs with examples." }
                     else { "Target length: 120 to 150 words in clean university-level paragraphs." }

        $prompt = "You are a university student writing an academic assignment answer. $styleHint Do not use markdown asterisks (**) or hashtags (#).`n`nQuestion: $QText"
        $prov = $ConfigHash["AI_PROVIDER"]

        function Run-OllamaLocal {
            $u = $ConfigHash["OLLAMA_URL"]
            $b = $u -replace '/api/generate$', ''
            $tags = Invoke-RestMethod -Uri "$b/api/tags" -Method Get -TimeoutSec 5
            $mods = @($tags.models | ForEach-Object { $_.name })
            if ($mods.Count -eq 0) { throw "No Ollama models installed." }
            $chosen = $mods[0]
            foreach ($m in $mods) { if ($m -eq $ConfigHash["OLLAMA_MODEL"] -or $m.StartsWith($ConfigHash["OLLAMA_MODEL"] + ":")) { $chosen = $m; break } }
            $body = @{ model = $chosen; prompt = $prompt; stream = $false; think = $false } | ConvertTo-Json -Depth 4
            $r = Invoke-RestMethod -Uri $u -Method Post -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -ContentType "application/json; charset=utf-8" -TimeoutSec 180
            $txt = if ($r.response) { $r.response } else { $r.thinking }
            return ($txt -replace '(?s)<think>.*?</think>', '' -replace '\*\*', '').Trim()
        }

        function Run-GeminiCloud {
            $k = $ConfigHash["GEMINI_API_KEY"]
            if (-not $k -or $k -eq "PASTE_YOUR_GEMINI_API_KEY_HERE") { throw "Gemini key missing." }
            $m = $ConfigHash["GEMINI_MODEL"]
            $uri = "https://generativelanguage.googleapis.com/v1beta/models/${m}:generateContent?key=$k"
            $body = @{ contents = @(@{ parts = @(@{ text = $prompt }) }) } | ConvertTo-Json -Depth 5
            $r = Invoke-RestMethod -Uri $uri -Method Post -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -ContentType "application/json; charset=utf-8" -TimeoutSec 60
            return ($r.candidates[0].content.parts[0].text -replace '\*\*', '').Trim()
        }

        try {
            if ($prov -eq "Gemini") {
                $ans = Run-GeminiCloud
            } elseif ($prov -eq "Ollama") {
                $ans = Run-OllamaLocal
            } else {
                try { $ans = Run-GeminiCloud } catch { $ans = Run-OllamaLocal }
            }
            return @{ Index = $Idx; Question = $QText; Answer = $ans; Ok = $true; WorkerPID = $PID }
        }
        catch {
            return @{ Index = $Idx; Question = $QText; Answer = "[FAILED: $_]"; Ok = $false; WorkerPID = $PID }
        }
    }

    $jobs = @()
    for ($i = 0; $i -lt $Questions.Count; $i++) {
        while ((Get-Job -State Running).Count -ge $maxJobs) {
            Start-Sleep -Milliseconds 250
        }
        $qItem = $Questions[$i]
        $job = Start-Job -ScriptBlock $workerScript -ArgumentList $qItem, $i, $Cfg
        Write-SafeLog "Spawned Background Worker Job #$($job.Id) for Q$($i+1)" "OS"
        $jobs += $job
    }

    Wait-Job -Job $jobs | Out-Null
    $results = @()
    foreach ($j in $jobs) {
        $res = Receive-Job -Job $j
        Remove-Job -Job $j -Force
        if ($res.Ok) {
            Write-SafeLog "Worker Job #$($j.Id) (Child PID:$($res.WorkerPID)) completed Q$($res.Index + 1)." "OK"
        } else {
            Write-SafeLog "Worker Job #$($j.Id) failed Q$($res.Index + 1): $($res.Answer)" "ERROR"
        }
        $results += $res
    }

    return ($results | Sort-Object Index)
}

# ------------------------------------------------------------------------------
# Interactive Menu Workflow
# ------------------------------------------------------------------------------
function Select-QuestionFile {
    $files = @(Get-ChildItem -Path $QuestionsDir -File | Where-Object { $_.Extension -in @(".txt", ".docx", ".pdf") })
    if ($files.Count -eq 0) {
        Write-Host "`n[!] No .txt, .docx, or .pdf files found in Questions\ folder." -ForegroundColor Yellow
        return $null
    }
    Write-Host "`nAvailable Question Files (.txt / .docx / .pdf):" -ForegroundColor Cyan
    for ($i = 0; $i -lt $files.Count; $i++) {
        Write-Host "  [$($i+1)] $($files[$i].Name)"
    }
    $choice = Read-Host "Select file number (1-$($files.Count))"
    $idx = 0
    if ([int]::TryParse($choice, [ref]$idx) -and $idx -ge 1 -and $idx -le $files.Count) {
        return $files[$idx - 1].FullName
    }
    return $null
}

function Select-TemplateFile {
    $tpls = @(Get-ChildItem -Path $TemplatesDir -Filter "*.docx" -File | Where-Object { -not $_.Name.StartsWith("~$") })
    Write-Host "`nCover Page Templates:" -ForegroundColor Cyan
    Write-Host "  [0] No Cover Page (Plain Document)"
    for ($i = 0; $i -lt $tpls.Count; $i++) {
        Write-Host "  [$($i+1)] $($tpls[$i].Name)"
    }
    $choice = Read-Host "Select cover template (default 1)"
    if ([string]::IsNullOrWhiteSpace($choice)) {
        if ($tpls.Count -gt 0) { return $tpls[0].FullName } else { return "" }
    }
    $idx = 0
    if ([int]::TryParse($choice, [ref]$idx) -and $idx -ge 1 -and $idx -le $tpls.Count) {
        return $tpls[$idx - 1].FullName
    }
    return ""
}

function Show-OSSystemTelemetry {
    $proc = Get-Process -Id $PID
    $ramMB = [math]::Round($proc.WorkingSet64 / 1MB, 2)
    $cpuSec = [math]::Round($proc.CPU, 2)
    $threads = $proc.Threads.Count
    $cfg = Get-AppConfig

    Write-Host "`n==================================================================" -ForegroundColor Cyan
    Write-Host "   OPERATING SYSTEMS TELEMETRY & RESOURCE MONITOR" -ForegroundColor Cyan
    Write-Host "==================================================================" -ForegroundColor Cyan
    Write-Host "  Host Process ID (PID)   : $PID ($($proc.ProcessName))"
    Write-Host "  Active OS Threads       : $threads"
    Write-Host "  Working Set Memory      : $ramMB MB"
    Write-Host "  CPU Time Consumed       : $cpuSec sec"
    Write-Host "  Synchronization Prim.   : Named System Mutex (Global\UniAssignOS_CriticalSection_Mutex)"
    Write-Host "  Concurrency Pool Limit  : $($cfg['MAX_PARALLEL_JOBS']) Parallel Background Worker Jobs"
    Write-Host "  Active Student Profile  : $($cfg['STUDENT_NAME']) ($($cfg['REG_NO']))"
    Write-Host "  University & Logo       : $($cfg['UNIVERSITY_NAME']) | Logo Set: $([bool]$cfg['LOGO_PATH'])"
    Write-Host "==================================================================" -ForegroundColor Cyan
    Read-Host "`nPress Enter to return to menu"
}

function Edit-ProfileAndLogo {
    $cfg = Get-AppConfig
    Write-Host "`n--- Configure University, Logo & Student Profile (Press Enter to keep current) ---" -ForegroundColor Cyan

    $u = Read-Host "University Name [$($cfg['UNIVERSITY_NAME'])]"
    if ($u) { $cfg["UNIVERSITY_NAME"] = $u }

    $d = Read-Host "Department [$($cfg['DEPARTMENT'])]"
    if ($d) { $cfg["DEPARTMENT"] = Normalize-Department $d }

    $n = Read-Host "Student Name [$($cfg['STUDENT_NAME'])]"
    if ($n) { $cfg["STUDENT_NAME"] = $n }

    $r = Read-Host "Registration No [$($cfg['REG_NO'])]"
    if ($r) { $cfg["REG_NO"] = $r }

    $s = Read-Host "Semester / Batch [$($cfg['SEMESTER'])]"
    if ($s) { $cfg["SEMESTER"] = $s }

    $t = Read-Host "Instructor Name [$($cfg['INSTRUCTOR_NAME'])]"
    if ($t) { $cfg["INSTRUCTOR_NAME"] = $t }

    $pickLogo = Read-Host "Do you want to select a University Logo image from your PC? (y/n)"
    if ($pickLogo -eq "y") {
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Title = "Select University Logo Image"
        $dlg.Filter = "Image Files (*.png;*.jpg;*.jpeg;*.bmp)|*.png;*.jpg;*.jpeg;*.bmp|All Files (*.*)|*.*"
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $cfg["LOGO_PATH"] = $dlg.FileName
            Write-Host "[OK] Logo selected: $($dlg.FileName)" -ForegroundColor Green
        }
    }

    $prov = Read-Host "AI Provider (Ollama / Gemini / Auto) [$($cfg['AI_PROVIDER'])]"
    if ($prov -in @("Ollama", "Gemini", "Auto")) { $cfg["AI_PROVIDER"] = $prov }

    $style = Read-Host "Answer Length (Short / Standard / Detailed) [$($cfg['ANSWER_STYLE'])]"
    if ($style -in @("Short", "Standard", "Detailed")) { $cfg["ANSWER_STYLE"] = $style }

    $jobs = Read-Host "Max Parallel OS Worker Jobs (1-4) [$($cfg['MAX_PARALLEL_JOBS'])]"
    if ($jobs -match '^[1-4]$') { $cfg["MAX_PARALLEL_JOBS"] = $jobs }

    Save-AppConfig $cfg
    Write-SafeLog "Updated multi-user configuration and logo settings in config.txt" "OK"
    Read-Host "Saved! Press Enter to return"
}

function Start-GenerationFlow {
    param([bool]$UseAI)
    $cfg = Get-AppConfig
    $qFile = Select-QuestionFile
    if (-not $qFile) { Read-Host "Cancelled. Press Enter"; return }

    $tplFile = Select-TemplateFile
    $fmtChoice = (Read-Host "Output format: [1] DOCX (default)  [2] PDF  [3] TXT").Trim()
    $fmt = switch ($fmtChoice) { "2" { "pdf" } "3" { "txt" } default { "docx" } }
    $zipChoice = (Read-Host "Also bundle a .ZIP file for submission? (y/n)").Trim().ToLower()
    $makeZip = ($zipChoice -eq "y")

    $execMode = "Sequential"
    if ($UseAI) {
        Write-Host "`nChoose AI Provider for this run:" -ForegroundColor Cyan
        Write-Host "  [1] Ollama (Local Model)"
        Write-Host "  [2] Gemini (Cloud API)"
        Write-Host "  [3] Auto (Gemini with Ollama Fallback)"
        $provChoice = (Read-Host "Select AI Provider (1-3, default 1)").Trim()
        switch ($provChoice) {
            "2" { $cfg["AI_PROVIDER"] = "Gemini" }
            "3" { $cfg["AI_PROVIDER"] = "Auto" }
            default { $cfg["AI_PROVIDER"] = "Ollama" }
        }
        Write-SafeLog "Selected AI Provider for run: $($cfg['AI_PROVIDER'])" "INFO"

        $modeChoice = (Read-Host "Execution Mode: [1] Parallel Worker Pool (OS Multithreading)  [2] Sequential").Trim()
        $execMode = if ($modeChoice -eq "2") { "Sequential" } else { "Parallel-Jobs" }
    } else {
        $execMode = "Manual-Blank"
    }

    $subjectName = ([System.IO.Path]::GetFileNameWithoutExtension($qFile) -replace '_', ' ')
    Write-SafeLog "Starting assignment generation for '$subjectName' [Mode: $execMode | Format: $fmt]" "OS"

    $questions = Get-QuestionsFromFile -FilePath $qFile
    if ($questions.Count -eq 0) {
        Write-SafeLog "No questions extracted from $qFile" "WARN"
        Read-Host "Press Enter"
        return
    }

    $qaList = @()
    $okCount = 0

    if (-not $UseAI) {
        foreach ($q in $questions) {
            $qaList += @{ question = $q; answer = "__MANUAL_BLANK__" }
            $okCount++
        }
    }
    elseif ($execMode -eq "Parallel-Jobs") {
        $resList = Invoke-ParallelAIQueries -Questions $questions -Cfg $cfg
        foreach ($r in $resList) {
            $qaList += @{ question = $r.Question; answer = $r.Answer }
            if ($r.Ok) { $okCount++ }
        }
    }
    else {
        for ($i = 0; $i -lt $questions.Count; $i++) {
            $q = $questions[$i]
            Write-SafeLog "Sequential query [$($i+1)/$($questions.Count)]: $q" "INFO"
            try {
                $ans = if ($cfg["AI_PROVIDER"] -eq "Gemini") { Invoke-GeminiAnswer $q $cfg }
                       elseif ($cfg["AI_PROVIDER"] -eq "Ollama") { Invoke-OllamaAnswer $q $cfg }
                       else { try { Invoke-GeminiAnswer $q $cfg } catch { Invoke-OllamaAnswer $q $cfg } }
                $qaList += @{ question = $q; answer = $ans }
                $okCount++
            }
            catch {
                Write-SafeLog "Failed Q$($i+1): $_" "ERROR"
                $qaList += @{ question = $q; answer = "[FAILED]" }
            }
        }
    }

    $outPath = Build-AssignmentDocument -SubjectName $subjectName -QAItems $qaList -TemplatePath $tplFile -Format $fmt -CreateZip $makeZip -Cfg $cfg
    $status = if ($okCount -eq $questions.Count) { "Success" } elseif ($okCount -gt 0) { "Partial" } else { "Failed" }
    $provUsed = if ($UseAI) { $cfg["AI_PROVIDER"] } else { "Manual" }

    Write-SafeReport -AssignmentName $subjectName -Provider $provUsed -Status $status -OutputFile ([System.IO.Path]::GetFileName($outPath)) -ExecMode $execMode
    Write-SafeLog "Completed: $outPath" "OK"

    $openNow = (Read-Host "Open generated document now? (y/n)").Trim().ToLower()
    if ($openNow -eq "y") { Start-Process $outPath }
    Read-Host "Press Enter to return to main menu"
}

# ------------------------------------------------------------------------------
# LAB REPORT MODE: safe command runner, real screenshots, per-task AI observations
# ------------------------------------------------------------------------------
function Test-SafeLabCommand {
    # Commands come from a document, so they are treated as untrusted.
    # Only read-only commands from a short list are ever run. Returns $null if safe, or the reason.
    param([string]$Command)
    if ($Command -match '[;&<>]' -or $Command.Contains('$(') -or $Command.Contains('`')) {
        return "it contains a character that is not allowed"
    }
    $segments = $Command -split '\|'
    $startOk = '^(Get-PSDrive|Get-ChildItem|Get-ItemProperty|Get-Item|Get-Process|Get-Service|Get-CimInstance|Get-ComputerInfo|Get-Date|reg\s+query|reg\s+export|systeminfo|hostname|whoami|tasklist)(\s|$)'
    if ($segments[0].Trim() -notmatch $startOk) {
        return "it is not on the safe list of read-only commands"
    }
    $filterOk = '^(Select-Object|Select|Sort-Object|Sort|Where-Object|Format-Table|ft|Format-List|fl|Out-String|Measure-Object)(\s|$)'
    for ($i = 1; $i -lt $segments.Count; $i++) {
        if ($segments[$i].Trim() -notmatch $filterOk) { return "the part after | is not a plain filter command" }
    }
    return $null
}

function Get-LabCommandToRun {
    # reg export always writes into the lab folder, because the C:\ root needs administrator rights
    param([string]$Command, [string]$OutDir)
    if ($Command -match '^reg\s+export\s+([A-Za-z_]+(\\[\w\.\-]+)*)\s+.+$') {
        $dest = Join-Path $OutDir "RegistryBackup.reg"
        return ('reg export {0} "{1}" /y' -f $Matches[1], $dest)
    }
    return $Command
}

function Get-LabCommandOutput {
    # Runs the command in a child PowerShell process and returns its text output
    param([string]$Command)
    $encoded = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes("& { $Command } 2>&1 | Out-String -Width 120"))
    $prevPref = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try {
        $out = & powershell.exe -NoProfile -ExecutionPolicy Bypass -OutputFormat Text -EncodedCommand $encoded 2>&1 | Out-String
    }
    finally { $ErrorActionPreference = $prevPref }
    return $out.TrimEnd()
}

function Initialize-LabWin {
    Add-Type -AssemblyName System.Drawing
    if (-not ('LabWin' -as [type])) {
        Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public class LabWin {
    [StructLayout(LayoutKind.Sequential)]
    public struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr FindWindow(string cls, string title);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
}
"@
    }
    [void][LabWin]::SetProcessDPIAware()
}

function Save-LabScreenshot {
    # Opens a real console window, runs the command in it, and captures that window as a PNG.
    # Returns $true only if a real screen capture was saved.
    param([string]$Command, [string]$PngPath)
    $id = [guid]::NewGuid().ToString("N").Substring(0, 8)
    $title = "LABSHOT_$id"
    $done = Join-Path $env:TEMP "labshot_$id.done"
    $tmpPs = Join-Path $env:TEMP "labshot_$id.ps1"
    $display = $Command.Replace("'", "''")
    $template = @'
$Host.UI.RawUI.WindowTitle = '__TITLE__'
try {
    $Host.UI.RawUI.BufferSize = New-Object System.Management.Automation.Host.Size(120, 400)
    $Host.UI.RawUI.WindowSize = New-Object System.Management.Automation.Host.Size(120, 32)
} catch { }
Clear-Host
Write-Host ('PS ' + $env:USERPROFILE + '> ' + '__DISPLAY__')
$ErrorActionPreference = 'Continue'
$lines = @(& { __COMMAND__ } 2>&1 | Out-String -Width 118 -Stream)
$lines | Select-Object -First 24
if ($lines.Count -gt 24) { Write-Host ('... ' + ($lines.Count - 24) + ' more lines not shown in this screenshot') -ForegroundColor DarkGray }
Set-Content -Path '__DONE__' -Value 'done'
Start-Sleep -Seconds 20
'@
    $script = $template.Replace('__TITLE__', $title).Replace('__DONE__', $done).Replace('__DISPLAY__', $display).Replace('__COMMAND__', $Command)
    Set-Content -Path $tmpPs -Value $script -Encoding UTF8
    $proc = $null
    try {
        Initialize-LabWin
        try {
            # conhost.exe forces the classic console window, even when Windows Terminal is the default
            $proc = Start-Process -FilePath "conhost.exe" -ArgumentList "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$tmpPs`"" -PassThru
        }
        catch {
            $proc = Start-Process -FilePath "powershell.exe" -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$tmpPs`"" -PassThru
        }
        $waited = 0
        while (-not (Test-Path $done) -and $waited -lt 60) { Start-Sleep -Milliseconds 500; $waited += 0.5 }
        if (-not (Test-Path $done)) { return $false }

        $hwnd = [LabWin]::FindWindow($null, $title)
        if ($hwnd -eq [IntPtr]::Zero) { return $false }
        [void][LabWin]::ShowWindow($hwnd, 9)
        [void][LabWin]::SetWindowPos($hwnd, [IntPtr](-1), 80, 60, 0, 0, [uint32]0x41)
        [void][LabWin]::SetForegroundWindow($hwnd)
        Start-Sleep -Milliseconds 1000

        $r = New-Object LabWin+RECT
        if (-not [LabWin]::GetWindowRect($hwnd, [ref]$r)) { return $false }
        $w = $r.Right - $r.Left
        $h = $r.Bottom - $r.Top
        if ($w -lt 300 -or $h -lt 150 -or $r.Left -lt -10000) { return $false }

        $bmp = New-Object System.Drawing.Bitmap($w, $h)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.CopyFromScreen($r.Left, $r.Top, 0, 0, $bmp.Size)
        $g.Dispose()
        $bmp.Save($PngPath, [System.Drawing.Imaging.ImageFormat]::Png)
        $bmp.Dispose()
        return (Test-Path $PngPath)
    }
    catch {
        Write-SafeLog "Screen capture failed: $($_.Exception.Message)" "WARN"
        return $false
    }
    finally {
        if ($proc) { try { & taskkill.exe /PID $proc.Id /T /F 2>&1 | Out-Null } catch { } }
        Remove-Item $tmpPs, $done -Force -ErrorAction SilentlyContinue
    }
}

function Save-RenderedConsoleImage {
    # Backup when the screen capture fails: draws the real captured text like a console.
    # The document caption says clearly that this is NOT a screen capture.
    param([string]$Command, [string]$OutputText, [string]$PngPath)
    Add-Type -AssemblyName System.Drawing
    $body = @($OutputText -split "`r?`n" | Select-Object -First 24)
    $lines = @("PS $env:USERPROFILE> $Command") + $body
    $font = New-Object System.Drawing.Font("Consolas", 11)
    $lineH = 19
    $bmp = New-Object System.Drawing.Bitmap(1000, (24 + $lineH * $lines.Count))
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.Clear([System.Drawing.Color]::FromArgb(12, 12, 12))
    $brush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(204, 204, 204))
    $y = 12
    foreach ($l in $lines) { $g.DrawString([string]$l, $font, $brush, 10, $y); $y += $lineH }
    $g.Dispose()
    $bmp.Save($PngPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
}

function Get-LabAIText {
    param([string]$Prompt, [hashtable]$Cfg)
    try {
        $prov = $Cfg["AI_PROVIDER"]
        if ($prov -eq "Gemini") { return (Invoke-GeminiAnswer $Prompt $Cfg) }
        elseif ($prov -eq "Ollama") { return (Invoke-OllamaAnswer $Prompt $Cfg) }
        else {
            try { return (Invoke-GeminiAnswer $Prompt $Cfg) } catch { return (Invoke-OllamaAnswer $Prompt $Cfg) }
        }
    }
    catch {
        Write-SafeLog "AI request failed: $($_.Exception.Message)" "ERROR"
        return "__MANUAL_BLANK__"
    }
}

function Start-LabFlow {
    $cfg = Get-AppConfig
    $files = @(Get-ChildItem -Path $LabsDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -eq ".docx" -and -not $_.Name.StartsWith('~$') })
    if ($files.Count -eq 0) {
        Write-Host "`n[!] Put your lab manual (.docx) inside the Labs folder first." -ForegroundColor Yellow
        Read-Host "Press Enter"
        return
    }
    Write-Host "`nLab manuals (.docx) in the Labs folder:" -ForegroundColor Cyan
    for ($i = 0; $i -lt $files.Count; $i++) { Write-Host "  [$($i+1)] $($files[$i].Name)" }
    $choice = Read-Host "Select lab number (1-$($files.Count))"
    $idx = 0
    if (-not ([int]::TryParse($choice, [ref]$idx) -and $idx -ge 1 -and $idx -le $files.Count)) { return }
    $labFile = $files[$idx - 1].FullName

    $ts = (Get-Date).ToString("yyyyMMdd_HHmmss")
    $jsonOut = Join-Path $env:TEMP "os_lab_parsed_$ts.json"
    Write-SafeLog "Spawning child Python process to read the lab manual..." "OS"
    & python (Join-Path $ToolsDir "parse_lab.py") $labFile $jsonOut
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $jsonOut)) {
        Write-SafeLog "Could not read the lab file (is python and python-docx installed?)." "ERROR"
        Read-Host "Press Enter"
        return
    }
    $lab = Get-Content -Path $jsonOut -Raw -Encoding UTF8 | ConvertFrom-Json
    Remove-Item $jsonOut -Force -ErrorAction SilentlyContinue
    $tasks = @($lab.tasks)
    if ($tasks.Count -eq 0) {
        Write-SafeLog "No 'Task N:' sections found in $labFile" "WARN"
        Read-Host "Press Enter"
        return
    }

    Write-Host "`nLab: $($lab.title)" -ForegroundColor Green
    foreach ($t in $tasks) {
        Write-Host "  Task $($t.id): $($t.title)"
        if ($t.gui) { Write-Host "      (window task: take this screenshot yourself)" -ForegroundColor DarkGray }
        foreach ($c in @($t.commands)) {
            $why = Test-SafeLabCommand $c
            if ($why) { Write-Host "      X $c  -> will NOT run: $why" -ForegroundColor Yellow }
            else      { Write-Host "      > $c" -ForegroundColor DarkGray }
        }
    }

    $tplFile = Select-TemplateFile
    $fmtChoice = (Read-Host "Output format: [1] DOCX (default)  [2] PDF  [3] TXT").Trim()
    $fmt = switch ($fmtChoice) { "2" { "pdf" } "3" { "txt" } default { "docx" } }
    $makeZip = ((Read-Host "Also bundle a .ZIP file for submission? (y/n)").Trim().ToLower() -eq "y")
    $doShots = ((Read-Host "Take real screenshots of each command? Windows will open and close by themselves - do not touch the mouse meanwhile (y/n, default y)").Trim().ToLower() -ne "n")
    Write-Host "AI writes the observations from your command output. That output (software names, paths) is sent to the AI provider." -ForegroundColor Yellow
    $useAI = ((Read-Host "Use AI for observations and discussion answers? (y/n, default y)").Trim().ToLower() -ne "n")
    if ($useAI) {
        Write-Host "  [1] Ollama (Local Model)   [2] Gemini (Cloud API)   [3] Auto (Gemini with Ollama Fallback)"
        $pc = (Read-Host "Select AI Provider (1-3, default 2)").Trim()
        switch ($pc) {
            "1" { $cfg["AI_PROVIDER"] = "Ollama" }
            "3" { $cfg["AI_PROVIDER"] = "Auto" }
            default { $cfg["AI_PROVIDER"] = "Gemini" }
        }
    }
    $cfg["ANSWER_STYLE"] = "Short"

    $safeLab = ($lab.title -replace '[^\w\- ]', '' -replace '\s+', '_').Trim('_')
    if ($safeLab.Length -gt 40) { $safeLab = $safeLab.Substring(0, 40) }
    if (-not $safeLab) { $safeLab = "Lab" }
    $workDir = Join-Path $AssignmentsDir "${safeLab}_${ts}_files"
    New-Item -ItemType Directory -Force -Path $workDir | Out-Null
    Write-SafeLog "Lab mode started: '$($lab.title)' ($($tasks.Count) tasks). Evidence folder: $workDir" "OS"

    $items = New-Object System.Collections.ArrayList
    $okAI = 0
    $failAI = 0
    foreach ($task in $tasks) {
        $heading = "Task $($task.id): $($task.title)"
        $cmds = @($task.commands)
        $taskItems = New-Object System.Collections.ArrayList
        $allOutput = ""
        $n = 0
        Write-SafeLog "---- $heading ----" "INFO"

        if ($cmds.Count -eq 0) {
            [void]$taskItems.Add(@{ lab = $true; question = $heading; heading = $heading; command = ""; image = ""; caption = ""; answer = ""; note = "Screenshot needed: take it yourself (Win + Shift + S) and paste it here." })
        }
        foreach ($cmd in $cmds) {
            $n++
            $head = if ($n -eq 1) { $heading } else { "" }
            $why = Test-SafeLabCommand $cmd
            if ($why) {
                Write-SafeLog "Not run: $cmd ($why)" "WARN"
                [void]$taskItems.Add(@{ lab = $true; question = $heading; heading = $head; command = $cmd; image = ""; caption = ""; answer = ""; note = "This command was not run automatically ($why). Run it yourself and paste the screenshot here." })
                continue
            }
            $runCmd = Get-LabCommandToRun $cmd $workDir
            Write-SafeLog "Running: $runCmd" "OS"
            $text = Get-LabCommandOutput $runCmd
            Set-Content -Path (Join-Path $workDir ("task{0}_cmd{1}_output.txt" -f $task.id, $n)) -Value $text -Encoding UTF8
            $allOutput += "`n" + $text

            $png = Join-Path $workDir ("task{0}_cmd{1}.png" -f $task.id, $n)
            $image = ""
            $caption = ""
            if ($doShots) {
                Write-SafeLog "Capturing screenshot for: $runCmd" "OS"
                if (Save-LabScreenshot $runCmd $png) {
                    $image = $png
                    $caption = "Figure: PowerShell console window showing the command and its output."
                }
                else {
                    Write-SafeLog "Real screen capture failed; drawing the captured output as an image instead." "WARN"
                    Save-RenderedConsoleImage $runCmd $text $png
                    $image = $png
                    $caption = "Figure: Console output image drawn from the captured command output (not a screen capture)."
                }
            }
            [void]$taskItems.Add(@{ lab = $true; question = $heading; heading = $head; command = $runCmd; image = $image; caption = $caption; answer = ""; note = "" })
        }

        if ($useAI) {
            $activity = (@($task.activity) -join " ")
            $aiText = $allOutput
            if ($env:USERNAME) { $aiText = $aiText -replace [regex]::Escape($env:USERNAME), "user" }
            if ($aiText.Length -gt 2500) { $aiText = $aiText.Substring(0, 2500) }
            if ($aiText.Trim()) {
                $prompt = "You are completing a Windows lab. Task: $heading. What the lab asks me to do: $activity. The command output below came from my computer. Write my observation in 2 to 4 plain sentences that mention concrete items from the output (names, paths or values). Output:`n$aiText"
            } else {
                $prompt = "You are completing a Windows lab. Task: $heading. What the lab asks me to do: $activity. Write my observation in 2 to 4 plain sentences."
            }
            Write-SafeLog "Asking AI for the observation of $heading" "INFO"
            $obs = Get-LabAIText $prompt $cfg
            Start-Sleep -Seconds 1
            if ($obs -eq "__MANUAL_BLANK__") { $failAI++ } else { $okAI++ }
            $last = $taskItems[$taskItems.Count - 1]
            $last["answer"] = $obs
        }
        else {
            $last = $taskItems[$taskItems.Count - 1]
            $last["answer"] = "__MANUAL_BLANK__"
        }
        foreach ($ti in $taskItems) { [void]$items.Add($ti) }

        foreach ($dq in @($task.discussion)) {
            $ans = "__MANUAL_BLANK__"
            if ($useAI) {
                Write-SafeLog "Asking AI: $dq" "INFO"
                $ans = Get-LabAIText "You are completing a Windows lab ($heading). Answer this discussion question: $dq" $cfg
                Start-Sleep -Seconds 1
                if ($ans -eq "__MANUAL_BLANK__") { $failAI++ } else { $okAI++ }
            }
            [void]$items.Add(@{ lab = $true; question = "Discussion: $dq"; heading = "Discussion: $dq"; command = ""; image = ""; caption = ""; answer = $ans; note = "" })
        }
    }

    $outPath = Build-AssignmentDocument -SubjectName $lab.title -QAItems $items.ToArray() -TemplatePath $tplFile -Format $fmt -CreateZip $makeZip -Cfg $cfg -TitlePrefix "Lab Report"
    $status = if (-not $useAI) { "Success" } elseif ($failAI -eq 0) { "Success" } elseif ($okAI -gt 0) { "Partial" } else { "Failed" }
    $provUsed = if ($useAI) { $cfg["AI_PROVIDER"] } else { "Manual" }
    Write-SafeReport -AssignmentName $lab.title -Provider $provUsed -Status $status -OutputFile ([System.IO.Path]::GetFileName($outPath)) -ExecMode "Lab-Mode"
    Write-SafeLog "Completed lab report: $outPath" "OK"
    Write-SafeLog "Evidence (screenshots, command outputs, registry backup) is in: $workDir" "OK"
    if ($failAI -gt 0) { Write-SafeLog "$failAI AI answer(s) failed and were left blank for you to fill in." "WARN" }

    if ((Read-Host "Open generated document now? (y/n)").Trim().ToLower() -eq "y") { Start-Process $outPath }
    if ((Read-Host "Open the evidence folder too? (y/n)").Trim().ToLower() -eq "y") { Start-Process $workDir }
    Read-Host "Press Enter to return to main menu"
}

# ------------------------------------------------------------------------------
# Main CLI Loop
# ------------------------------------------------------------------------------
while ($true) {
    Clear-Host
    $cfg = Get-AppConfig
    Write-Host "==================================================================" -ForegroundColor Green
    Write-Host "   $($cfg['UNIVERSITY_NAME'].ToUpper())" -ForegroundColor Green
    Write-Host "   AUTOMATED ASSIGNMENT GENERATOR (BATCH + POWERSHELL + OS ENGINE)" -ForegroundColor Green
    Write-Host "==================================================================" -ForegroundColor Green
    Write-Host " Active User : $($cfg['STUDENT_NAME']) ($($cfg['REG_NO']))" -ForegroundColor Cyan
    Write-Host " AI Engine   : $($cfg['AI_PROVIDER']) ($($cfg['OLLAMA_MODEL'])) | Parallel Jobs: $($cfg['MAX_PARALLEL_JOBS'])" -ForegroundColor Cyan
    Write-Host "==================================================================" -ForegroundColor Green
    Write-Host " 1. Generate Assignment with AI (Parallel Worker Pool / Sequential)"
    Write-Host " 2. Generate Assignment Manually (Blank Answer Sheet)"
    Write-Host " L. Lab Report Mode (runs lab commands, screenshots, AI answers per task)" -ForegroundColor Yellow
    Write-Host " 3. Configure Student Profile, University Logo & AI Settings"
    Write-Host " 4. View OS Process, Thread & Mutex Telemetry"
    Write-Host " 5. View Execution Log File (app.log)"
    Write-Host " 6. Open Assignments Folder"
    Write-Host " 7. Open Questions Folder"
    Write-Host " 8. Open Templates Folder"
    Write-Host " 9. Exit"
    Write-Host "==================================================================" -ForegroundColor Green

    $sel = (Read-Host "Select an option (1-9 or L)").Trim()
    switch ($sel) {
        "1" { Start-GenerationFlow -UseAI $true }
        "2" { Start-GenerationFlow -UseAI $false }
        "L" {
            try { Start-LabFlow }
            catch { Write-SafeLog "Lab mode stopped: $($_.Exception.Message)" "ERROR"; Read-Host "Press Enter to return to the menu" }
        }
        "3" { Edit-ProfileAndLogo }
        "4" { Show-OSSystemTelemetry }
        "5" {
            if (Test-Path $LogFile) { Get-Content $LogFile -Tail 35 | ForEach-Object { Write-Host $_ } }
            else { Write-Host "No log file yet." }
            Read-Host "`nPress Enter to continue"
        }
        "6" { Start-Process $AssignmentsDir }
        "7" { Start-Process $QuestionsDir }
        "8" { Start-Process $TemplatesDir }
        "9" {
            Write-SafeLog "Session terminated cleanly by user." "INFO"
            $Global:AppMutex.Dispose()
            exit 0
        }
        default { Write-Host "Invalid selection." -ForegroundColor Yellow; Start-Sleep -Seconds 1 }
    }
}
