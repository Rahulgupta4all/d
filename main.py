from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import PlainTextResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from typing import Dict, List, Any
from uuid import uuid4
from docx import Document
import io
import re
import html

app = FastAPI(title="MR DOCX→XML Prototype (Decipher)")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.mount("/", StaticFiles(directory="static", html=True), name="static")

SESSIONS: Dict[str, Dict[str, Any]] = {}

# ---------- Parsing Helpers ----------
qstart_re = re.compile(r"^(?:Section\s+[A-Z]\s*[-:]\s*)?(?:Q?\s*\d+[\.:])\s*", re.I)
select_one_re = re.compile(r"\((?:SP)\)|select one|single\s*select", re.I)
select_multi_re = re.compile(r"\((?:MP)\)|select all|multiple\s*responses|multi\s*select", re.I)
max_re = re.compile(r"(?:up to|max(?:imum)? of)\s*(\d+)", re.I)
min_re = re.compile(r"(?:at least|min(?:imum)?)\s*(\d+)", re.I)


def _is_question_start(text: str) -> bool:
    return bool(qstart_re.match(text.strip()))


def _clean(s: str) -> str:
    return " ".join(s.split())


def _is_option_line(text: str) -> bool:
    t = text.strip()
    return bool(re.match(r"^(?:[\u2022\-\*]|\(?\d+[\)\.]|\(?[a-zA-Z][\)\.]|\d+\.)\s+", t)) or len(t) > 0 and t.startswith("-")


def _strip_bullet(text: str) -> str:
    t = text.strip()
    t = re.sub(r"^(?:[\u2022\-\*]|\(?\d+[\)\.]|\(?[a-zA-Z][\)\.]|\d+\.)\s+", "", t)
    return t.strip()


def detect_first_question_idx(doc: Document) -> int:
    for i, p in enumerate(doc.paragraphs):
        if _is_question_start(p.text):
            return i
    return 0


def parse_docx(file_bytes: bytes) -> Dict[str, Any]:
    doc = Document(io.BytesIO(file_bytes))
    start_idx = detect_first_question_idx(doc)

    # Flatten the body order preserving paragraphs and tables
    blocks: List[Dict[str, Any]] = []
    body = doc._element.body
    for child in body:
        tag = child.tag.rsplit('}', 1)[-1]
        if tag == 'p':
            for p in doc.paragraphs:
                if p._p is child:
                    blocks.append({"type": "p", "obj": p})
                    break
        elif tag == 'tbl':
            for t in doc.tables:
                if t._tbl is child:
                    blocks.append({"type": "tbl", "obj": t})
                    break

    # Locate the starting block index (based on paragraph index)
    para_count = 0
    start_block_idx = 0
    for i, b in enumerate(blocks):
        if b["type"] == "p":
            if para_count == start_idx:
                start_block_idx = i
                break
            para_count += 1

    questions: List[Dict[str, Any]] = []
    q_num = 0
    i = start_block_idx
    while i < len(blocks):
        b = blocks[i]
        if b["type"] == "p":
            text = b["obj"].text.strip()
            if not text:
                i += 1
                continue
            if _is_question_start(text):
                q_num += 1
                number_match = re.match(r"^(Q?\s*\d+)[\.:]?\s*(.*)$", text, re.I)
                qid = number_match.group(1).replace(" ", "") if number_match else f"Q{q_num}"
                qtext = number_match.group(2).strip() if number_match else text

                qtype = "single"
                if select_multi_re.search(text):
                    qtype = "multi"
                elif select_one_re.search(text):
                    qtype = "single"

                constraints = {}
                mx = max_re.search(text)
                mn = min_re.search(text)
                if mx:
                    constraints["max"] = int(mx.group(1))
                if mn:
                    constraints["min"] = int(mn.group(1))
                if qtype == "single" and not constraints:
                    constraints = {"min": 1, "max": 1}

                options = []
                rows = []
                cols = []
                j = i + 1
                consumed_until = i
                while j < len(blocks):
                    nb = blocks[j]
                    if nb["type"] == "p":
                        t = nb["obj"].text.strip()
                        if not t:
                            j += 1
                            continue
                        if _is_question_start(t):
                            break
                        if _is_option_line(t):
                            options.append(_strip_bullet(t))
                            consumed_until = j
                            j += 1
                            continue
                        if options:
                            break
                        consumed_until = j
                        j += 1
                        continue
                    elif nb["type"] == "tbl":
                        table = nb["obj"]
                        matrix = [[_clean(cell.text) for cell in row.cells] for row in table.rows]
                        if matrix and len(matrix) >= 2 and len(matrix[0]) >= 2:
                            cols = [{"code": f"c{k+1}", "text": c} for k, c in enumerate(matrix[0][1:]) if c]
                            rows = [{"code": f"r{r}", "text": rr[0]} for r, rr in enumerate(matrix[1:], start=1) if rr and rr[0]]
                            qtype = "grid"
                            consumed_until = j
                        j += 1
                        break
                qobj: Dict[str, Any] = {
                    "id": qid,
                    "number": qid,
                    "type": qtype,
                    "text": qtext,
                }

                if qtype in ("single", "multi"):
                    opt_list = []
                    code = 1
                    for opt in options:
                        otext = opt
                        flags = {}
                        if re.search(r"other.*specify|specify.*other", otext, re.I):
                            flags["otherSpecify"] = True
                        if re.search(r"none of the above|don\'t know|do not know|na|not applicable|prefer not to say", otext, re.I):
                            flags["exclusive"] = True
                        opt_list.append({"code": str(code), "text": otext, **flags})
                        code += 1
                    qobj["options"] = opt_list
                    qobj["constraints"] = constraints or {"min": 1, "max": 1 if qtype == "single" else len(opt_list)}
                elif qtype == "grid":
                    qobj["rows"] = rows
                    qobj["columns"] = cols
                    qobj["gridProps"] = {"singlePerRow": True}

                questions.append(qobj)
                i = consumed_until
        i += 1

    survey = {"surveyId": str(uuid4()), "questions": questions}
    return survey


def question_to_xml(q: Dict[str, Any]) -> str:
    """
    Render a single question in Decipher XML:
      - Single select  -> <radio>
      - Multi select   -> <checkbox> (+ atleast/atmost)
      - Grid          -> <radio> (single per row) or <checkbox> (multi per row)
    Inserts a default <comment> just below <title> unless suppressed or already in title.
    """
    def esc(s: str) -> str:
        return html.escape(s or "", quote=True)

    def is_noanswer(label: str) -> bool:
        return bool(re.search(r"(prefer\s+not\s+to\s+say|don'?t\s*know|not\s*applicable|\bN/?A\b)", label or "", re.I))

    def default_instruction(qtype: str, cons: dict, grid_single: bool = True) -> str:
        if qtype == "single":
            return "Select one."
        if qtype == "multi":
            mx = cons.get("max")
            if isinstance(mx, int) and mx > 0:
                return f"Select up to {mx}."
            return "Select all that apply."
        if qtype == "grid":
            return "Select one per row." if grid_single else "Select all that apply in each row."
        return ""

    def contains_instruction(txt: str) -> bool:
        return bool(re.search(r"(select\s+one|select\s+all\s+that\s+apply|up\s*to\s*\d+)", txt or "", re.I))

    t = q.get("type")
    qid = q.get("id") or q.get("number") or "Q1"
    text = q.get("text", "")

    # Shuffle detection & overrides
    exp_shuffle = q.get("_shuffle")
    has_rand = bool(re.search(r"randomiz(e|ed|ation)", text, re.I))
    rand_cols = bool(re.search(r"randomize\s+col(umns?)", text, re.I))
    rand_rows = bool(re.search(r"randomize\s+rows?", text, re.I))
    shuffle_rows = False
    shuffle_cols = False
    if exp_shuffle == "rows":
        shuffle_rows = True
    elif exp_shuffle == "cols":
        shuffle_cols = True
    elif exp_shuffle == "none":
        shuffle_rows = False; shuffle_cols = False
    else:
        if rand_cols:
            shuffle_cols = True
        elif rand_rows or (has_rand and q.get("type") in ("single","multi","grid")):
            shuffle_rows = True

    # Whether to add <comment>
    suppress_comment = bool(q.get("_nocomment")) or contains_instruction(text)

    if t == "single":
        attrs = [f'label="{esc(qid)}"', 'optional="0"']
        if shuffle_rows:
            attrs.append('shuffle="rows"')
        lines = [f'<radio {' '.join(attrs)}>', f'  <title>{esc(text)}</title>']
        if not suppress_comment:
            lines.append(f'  <comment>{default_instruction("single", {})}</comment>')
        for i, o in enumerate(q.get("options", []), start=1):
            otext = o.get("text", "")
            rlabel = f"r{i}"
            if is_noanswer(otext):
                lines.append(f'  <noanswer label="{esc(rlabel)}">{esc(otext)}</noanswer>')
                continue
            cell_attrs = []
            if o.get("exclusive"):
                cell_attrs.append('exclusive="1"')
            # Anchor exclusive/NA rows when shuffling rows
            if (q.get('_anchor') and shuffle_rows) or (shuffle_rows and is_noanswer(otext)):
                if o.get('exclusive') or is_noanswer(otext):
                    cell_attrs.append('randomize="0"')
            if o.get("otherSpecify"):
                cell_attrs.append('open="1" openSize="25"')
            attr = (" " + " ".join(cell_attrs)) if cell_attrs else ""
            lines.append(f'  <row label="{esc(rlabel)}"{attr}>{esc(otext)}</row>')
        lines.append("</radio>")
        return "\n".join(lines)

    if t == "multi":
        cons = q.get("constraints", {}) or {}
        atleast = cons.get("min")
        atmost = cons.get("max")
        q_attrs = [f'label="{esc(qid)}"']
        if isinstance(atleast, int) and atleast > 0:
            q_attrs.append(f'atleast="{atleast}"')
        if isinstance(atmost, int) and atmost > 0:
            q_attrs.append(f'atmost="{atmost}"')
        if shuffle_rows:
            q_attrs.append('shuffle="rows"')
        head = f'<checkbox ' + " ".join(q_attrs) + ">"
        lines = [head, f'  <title>{esc(text)}</title>']
        if not suppress_comment:
            lines.append(f'  <comment>{default_instruction("multi", cons)}</comment>')
        for i, o in enumerate(q.get("options", []), start=1):
            otext = o.get("text", "")
            rlabel = f"r{i}"
            if is_noanswer(otext):
                lines.append(f'  <noanswer label="{esc(rlabel)}">{esc(otext)}</noanswer>')
                continue
            cell_attrs = []
            if o.get("exclusive"):
                cell_attrs.append('exclusive="1"')
            if (q.get('_anchor') and shuffle_rows) or (shuffle_rows and is_noanswer(otext)):
                if o.get('exclusive') or is_noanswer(otext):
                    cell_attrs.append('randomize="0"')
            if o.get("otherSpecify"):
                cell_attrs.append('open="1" openSize="25"')
            attr = (" " + " ".join(cell_attrs)) if cell_attrs else ""
            lines.append(f'  <row label="{esc(rlabel)}"{attr}>{esc(otext)}</row>')
        lines.append("</checkbox>")
        return "\n".join(lines)

    if t == "grid":
        gp = q.get("gridProps", {}) or {}
        single_per_row = bool(gp.get("singlePerRow", True))
        outer = "radio" if single_per_row else "checkbox"
        attrs = [f'label="{esc(qid)}"']
        if shuffle_rows:
            attrs.append('shuffle="rows"')
        if shuffle_cols:
            attrs.append('shuffle="cols"')
        lines = [f'<{outer} {' '.join(attrs)}>']
        lines.append(f'  <title>{esc(text)}</title>')
        if not suppress_comment:
            lines.append(f'  <comment>{default_instruction("grid", {}, single_per_row)}</comment>')
        for c in q.get("columns", []):
            clab = c.get("code") or c.get("label") or ""
            lines.append(f'  <col label="{esc(clab)}">{esc(c.get("text",""))}</col>')
        for r in q.get("rows", []):
            rlab = r.get("code") or r.get("label") or ""
            lines.append(f'  <row label="{esc(rlab)}">{esc(r.get("text",""))}</row>')
        lines.append(f'</{outer}>')
        return "\n".join(lines)

    return ""


class ParseResponse(BaseModel):
    sessionId: str
    survey: Dict[str, Any]


@app.post("/parse", response_model=ParseResponse)
async def parse(file: UploadFile = File(...)):
    if not file.filename.lower().endswith('.docx'):
        raise HTTPException(status_code=400, detail="Only .docx files are supported.")
    file_bytes = await file.read()
    survey = parse_docx(file_bytes)
    session_id = str(uuid4())
    SESSIONS[session_id] = survey
    return ParseResponse(sessionId=session_id, survey=survey)


@app.get("/xml/{sessionId}/{questionId}", response_class=PlainTextResponse)
async def xml(sessionId: str, questionId: str, multi: int | None = None, nocomment: int | None = None, anchor: int | None = None, shuffle: str | None = None):
    survey = SESSIONS.get(sessionId)
    if not survey:
        raise HTTPException(status_code=404, detail="Session not found. Upload a file first.")
    q = next((x for x in survey.get("questions", []) if x.get("id") == questionId), None)
    if not q:
        raise HTTPException(status_code=404, detail="Question not found.")

    # Apply overrides to a shallow copy
    q = dict(q)
    if q.get("type") == "grid" and multi is not None:
        gp = dict(q.get("gridProps", {}))
        gp["singlePerRow"] = not bool(multi)
        q["gridProps"] = gp

    # Attach generator options
    q["_nocomment"] = bool(nocomment)
    if shuffle in ("rows", "cols", "none"):
        q["_shuffle"] = shuffle
    q["_anchor"] = bool(anchor)

    xml_str = question_to_xml(q)
    return PlainTextResponse(content=xml_str, media_type="text/xml; charset=utf-8")


@app.get("/xml/{sessionId}", response_class=PlainTextResponse)
async def xml_full(sessionId: str):
    """Return a full <survey> wrapper with all parsed questions in Decipher XML."""
    survey = SESSIONS.get(sessionId)
    if not survey:
        raise HTTPException(status_code=404, detail="Session not found. Upload a file first.")
    parts = ["<survey>"]
    for q in survey.get("questions", []):
        parts.append(question_to_xml(q))
    parts.append("</survey>")
    xml_str = "\n".join(parts)
    return PlainTextResponse(content=xml_str, media_type="text/xml; charset=utf-8")
