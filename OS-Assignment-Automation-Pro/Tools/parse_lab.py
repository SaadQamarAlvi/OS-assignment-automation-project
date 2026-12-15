# parse_lab.py - turns a lab manual (.docx) into a list of tasks, commands and discussion questions.
# Usage: python parse_lab.py <lab.docx> <output.json>
import sys, re, json
from docx import Document

def clean(t):
    # Word often swaps straight quotes and spaces for fancy ones; PowerShell needs plain ones
    for a, b in (("\u201c", '"'), ("\u201d", '"'), ("\u2018", "'"), ("\u2019", "'"), ("\u00a0", " ")):
        t = t.replace(a, b)
    return t.strip()

# label line (without the colon) -> what the lines under it mean
LABELS = {
    "command": "cmd", "additional command": "cmd", "simplified view": "cmd",
    "example": "cmd", "additional practice": "cmd",
    "example output": "skip", "purpose": "skip", "explanation": "skip",
    "background": "skip", "scenario": "skip", "verification": "activity",
    "activity": "activity", "practice": "activity", "observation": "activity",
    "discussion": "disc",
}
# lines that really are commands (everything else under a Command label is ignored)
CMD_START = re.compile(r"^(Get-|Set-|reg\s|regedit\b|Select|Sort|Where|Format-|systeminfo|hostname|whoami|dir\b|tasklist)", re.I)

def parse(path):
    d = Document(path)
    lines = [clean(p.text) for p in d.paragraphs if clean(p.text)]
    title = next((l for l in lines if re.match(r"^Lab\s+\d+", l, re.I)), "Lab Report")
    tasks, cur, mode, stop = [], None, None, False
    for t in lines:
        m = re.match(r"^Task\s+(\d+)\s*[:\-\u2013]\s*(.+)$", t, re.I)
        if m:
            cur = {"id": int(m.group(1)), "title": m.group(2).strip(), "commands": [], "activity": [], "discussion": [], "gui": False}
            tasks.append(cur); mode = None; stop = False
            continue
        if re.match(r"^Part\s+[A-Z]\b", t):
            # Parts that are not tasks (e.g. the final mini audit) end the current task
            if re.search(r"audit|challenge", t, re.I):
                stop = True
            mode = None
            continue
        if re.match(r"^(Deliverables|Mini Challenge|Investigation Tasks)\b", t, re.I):
            stop = True
            continue
        if cur is None or stop:
            continue
        low = t.rstrip(":").strip().lower()
        if low in LABELS:
            mode = LABELS[low]
            continue
        if mode == "cmd":
            prev = cur["commands"][-1] if cur["commands"] else ""
            if prev.endswith("`") or prev.endswith("|"):
                cur["commands"][-1] = prev + " " + t      # command continues on this line
            elif CMD_START.match(t):
                cur["commands"].append(t)
        elif mode == "activity":
            cur["activity"].append(t)
            if re.match(r"^regedit$", t, re.I):
                cur["gui"] = True
        elif mode == "disc":
            cur["discussion"].append(t)
    out = []
    for task in tasks:
        cmds = []
        for c in task["commands"]:
            c = re.sub(r"`\s*", " ", c)                    # remove line-continuation backticks
            c = re.sub(r"\s{2,}", " ", c).strip()
            # The lab text loses the backslash before the star; without it the command returns nothing useful
            c = re.sub(r"\\Uninstall\*", r"\\Uninstall\\*", c)
            if c.lower() != "regedit":
                cmds.append(c)
        task["commands"] = cmds
        task["discussion"] = [q for q in task["discussion"] if q.endswith("?")]
        out.append(task)
    return {"title": title, "tasks": out}

if __name__ == "__main__":
    result = parse(sys.argv[1])
    with open(sys.argv[2], "w", encoding="utf-8") as f:
        json.dump(result, f, indent=2, ensure_ascii=False)
    n_cmd = sum(len(t["commands"]) for t in result["tasks"])
    print(f"Parsed {len(result['tasks'])} tasks, {n_cmd} commands")
