# ==============================================================================
# Main.ps1 - Operating Systems Project: Automated Assignment Utility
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
$ConfigPath     = Join-Path $RootDir "config.txt"
$LogFile        = Join-Path $LogsDir "app.log"
$ReportCsv      = Join-Path $ReportsDir "report.csv"

Add-Type -AssemblyName System.Windows.Forms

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
        GEMINI_MODEL      = "gemini-2.5-flash"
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
        "GEMINI_API_KEY=$($Cfg['GEMINI_API_KEY'])"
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
        [hashtable]$Cfg
    )
    $timestamp = (Get-Date).ToString("yyyyMMdd_HHmmss")
    $datePretty = (Get-Date).ToString("MMMM dd, yyyy")
    $safeSubj = ($SubjectName -replace '[^\w\- ]', '' -replace '\s+', '_').Trim('_')
    if (-not $safeSubj) { $safeSubj = "Assignment" }
    $outName = "${safeSubj}_${timestamp}.${Format}"
    $outPath = Join-Path $AssignmentsDir $outName

    $jobData = @{
        subject       = $SubjectName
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
    hr = hp.add_run(f"Assignment: {subject}")
    hr.bold = True
    hr.font.name = "Times New Roman"
    hr.font.size = Pt(16)

    for idx, item in enumerate(qa_items, start=1):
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
            story = [Paragraph(f"Assignment: {subject}", ts)]
            for idx, item in enumerate(qa_items, start=1):
                story.append(Paragraph(f"Q{idx}. {item['question']}", qs))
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
        return if ($tpls.Count -gt 0) { $tpls[0].FullName } else { "" }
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
    Write-Host " 3. Configure Student Profile, University Logo & AI Settings"
    Write-Host " 4. View OS Process, Thread & Mutex Telemetry"
    Write-Host " 5. View Execution Log File (app.log)"
    Write-Host " 6. Open Assignments Folder"
    Write-Host " 7. Open Questions Folder"
    Write-Host " 8. Open Templates Folder"
    Write-Host " 9. Exit"
    Write-Host "==================================================================" -ForegroundColor Green

    $sel = (Read-Host "Select an option (1-9)").Trim()
    switch ($sel) {
        "1" { Start-GenerationFlow -UseAI $true }
        "2" { Start-GenerationFlow -UseAI $false }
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
