#!/usr/bin/env python3
"""Word bridge server (Mac side).

Lets a remote Claude make tracked edits, through MCP tools, in documents that are open in Word on this Mac.

- Listens on a Unix socket only this user can reach; a connection presents the token first, then speaks MCP (newline-delimited JSON-RPC).
- Only documents listed in config.json can be touched (by file name, or pinned to one file by full path or URL),
  and only tracked edits and comments are made;
  it never saves or closes a document, and never accepts or rejects a revision.
- Every write is recorded in audit.log.
- A background thread keeps the SSH reverse tunnel to the remote host alive. It only reuses the master connection
  you already opened, does nothing when that is gone, and never tries to log in by itself.

Standard library only.
"""
import base64
import contextlib
import difflib
import hashlib
import hmac
import http.server
import json
import os
import re
import secrets
import socket
import struct
import subprocess
import sys
import threading
import time
import unicodedata
import urllib.parse

import equation

BASE = os.environ.get("WORD_BRIDGE_HOME") or os.path.expanduser("~/.word-bridge")
CONFIG_PATH = os.path.join(BASE, "config.json")
TOKEN_PATH = os.path.join(BASE, "token")
AUDIT_PATH = os.path.join(BASE, "audit.log")
SCRIPT_PATH = os.path.join(BASE, "word_ops.applescript")

US, RS, GS = "\x1f", "\x1e", "\x1d"
SERVER_INFO = {"name": "word-bridge", "version": "1.7.0"}
MAX_IMAGE_BYTES = 120 * 1024 * 1024
KNOWN_PROTOCOLS = ("2025-06-18", "2025-03-26", "2024-11-05")

INSTRUCTIONS = (
    "These tools act directly on documents that are ALREADY OPEN in Word on the user's Mac; every change shows up at once in the window the user is looking at.\n"
    "Rules:\n"
    "1. Every edit is written as a tracked change for the user to accept or reject. You cannot save or close a document, or accept or reject revisions.\n"
    "2. Before editing, read the CURRENT content with word_read_document or word_find_text. The user may have just changed it, "
    "so do not rely on the .docx on disk or on text you remember.\n"
    "3. find/anchor text must match the document character for character and occur exactly once. If it occurs more than once, add context to make it unique, "
    "or pick one with occurrence. Prefer snippets that stay within one paragraph.\n"
    "4. Change only the small piece that needs changing instead of rewriting whole paragraphs, so the tracked changes stay readable.\n"
    "5. Pictures: word_list_images shows the inline pictures, word_replace_image replaces one whole, and word_insert_image adds a new one "
    "next to an anchor text (for a figure, in front of the start of its caption). The default is a 900 dpi PNG. "
    "In text you read, a picture shows up as a single / character. "
    "Table structure and layout are beyond these tools, so tell the user when those are needed.\n"
    "6. Text you read does not include tracked deletions: it is the document as it would be after accepting all changes.\n"
    "7. Fields (citations such as Zotero's, the bibliography, cross-references, a table of contents, hyperlinks) are protected. Text around a citation can be edited "
    "and the citation stays intact; an edit that would rewrite or delete a field is refused unless you pass allow_field_changes. "
    "A citation shows up in the text as its number or label, for example the 3,4 in 'levels3,4.'; keep it unchanged in replace.\n"
    "8. Every write is checked by reading the document back, and the result shows the passage as it now reads. "
    "If a result carries a WARNING, stop editing that document and tell the user.\n"
    "9. Equations: word_insert_equation writes a real Word equation from LaTeX, inline or as a display equation in a paragraph of its own. "
    "Write the surrounding sentence first with word_insert_text, then place each equation after or before normal text. "
    "In text you read, an equation shows up as ⟦…⟧ with its layout flattened (a fraction a over b reads ⟦a b⟧); "
    "in a document with many equations they are not grouped, and each reads as short fragments, often in mathematical italic letters, on lines of their own. "
    "Never use an equation's text or the brackets as find or anchor, and do not edit inside it. "
    "To correct an equation, remove it with word_delete_equation and insert a new one. "
    "To change the font or size of equations (one, all, or only those in a given font), use word_format_equation, with dry_run=true first. "
    "The read-back cannot show whether a formula looks right, so tell the user which formula you put where.\n"
    "10. Formatting: word_format_text makes text bold, italic, underlined, coloured, highlighted, superscript or subscript (or undoes that) "
    "as a tracked formatting change, without touching the text. Text you read carries no formatting, so ask the user or look at the passage's meaning "
    "when it matters what the formatting is now. Do not delete and retype text only to change its formatting."
)

word_lock = threading.Lock()
log_lock = threading.Lock()


def log(msg):
    with log_lock:
        sys.stderr.write(time.strftime("%Y-%m-%d %H:%M:%S ") + msg + "\n")
        sys.stderr.flush()


def audit(entry):
    entry = dict(entry, time=time.strftime("%Y-%m-%d %H:%M:%S"))
    with log_lock:
        with open(AUDIT_PATH, "a", encoding="utf-8") as fh:
            fh.write(json.dumps(entry, ensure_ascii=False) + "\n")


def load_config():
    with open(CONFIG_PATH, encoding="utf-8") as fh:
        return json.load(fh)


def load_token():
    with open(TOKEN_PATH, encoding="utf-8") as fh:
        return fh.read().strip()


class ToolError(Exception):
    """An error to report back to the model. code is the Word script's error code, when there is one."""

    def __init__(self, message, code=None, detail=""):
        super().__init__(message)
        self.code = code
        self.detail = detail


# ---------------------------------------------------------------- Calling Word

def run_word(*args, timeout=150):
    """Run word_ops.applescript and return the raw string that follows the leading OK."""
    with word_lock:
        try:
            # Read as bytes: Word's paragraph mark is \r, and text mode would silently turn it into \n
            proc = subprocess.run(
                ["/usr/bin/osascript", SCRIPT_PATH, *[str(a) for a in args]],
                capture_output=True, timeout=timeout,
            )
        except subprocess.TimeoutExpired:
            raise ToolError("Word did not respond in time (it may be showing a dialog, or the document is very large).")
    out = proc.stdout.decode("utf-8", errors="replace")
    if out.endswith("\n"):
        out = out[:-1]
    if proc.returncode != 0 and not out:
        raise ToolError("Could not call Word: " + proc.stderr.decode("utf-8", errors="replace").strip()[:300])
    head, _, rest = out.partition(US)
    if head == "OK":
        return rest
    code, _, detail = rest.partition(US)
    raise ToolError(explain_error(code, detail), code, detail)


def explain_error(code, detail):
    if code == "not_open":
        return "This document is not open in Word right now. Ask the user to open it first."
    if code == "duplicate_name":
        return DUPLICATE_REFUSAL
    if code == "wrong_file":
        return WRONG_FILE_REFUSAL
    if code == "lost_document":
        return LOST_REFUSAL
    if code == "notfound":
        return ("This text was not found in the document's current content (it must match character for character, including spaces and punctuation). "
                "Check the current text with word_find_text or word_read_document first.")
    if code == "ambiguous":
        return (f"This text occurs {detail} times in the document, so it is unclear which one to change. "
                "Add context to make it unique, or use occurrence to pick one (counting from 1).")
    if code == "badocc":
        return f"occurrence is out of range: this text occurs only {detail} times."
    if code == "verify_failed":
        return ("The text read back at the located position did not match, so nothing was changed. "
                "This can happen when the snippet has a footnote mark, a combining character or an existing revision at its edge. Use a nearby snippet as the anchor. "
                f"(Read at that position: {detail[:80]!r})")
    if code == "in_field":
        return ("This spot is inside a field (a citation, the bibliography, a cross-reference, a table of contents or a hyperlink), so nothing was changed. "
                "Word regenerates what a field shows, and an edit there would be lost or would break the field. Use text outside the field instead. "
                "To change the field's own text on purpose, call word_replace_text with allow_field_changes=true.")
    if code == "field_in_range":
        return FIELD_REFUSAL
    if code == "format_field":
        return ("The text to format is or includes a field (a citation, the bibliography, a cross-reference or a hyperlink), so nothing was changed. "
                "Word or Zotero regenerates what a field shows and would drop formatting set on it by hand. "
                "Format the text next to the field instead, or pass allow_field_changes=true to format it anyway.")
    if code == "in_equation":
        return ("This spot is inside an equation, so nothing was changed: these tools do not write into an equation. "
                "Use normal text outside it. To change the equation itself, remove it with word_delete_equation and insert a corrected one with word_insert_equation.")
    if code == "after_equation":
        return ("This spot is at the very end of an equation and is not followed by normal text (a paragraph mark, a field, a picture or a tracked deletion comes next), "
                "so Word would make the new content part of the equation. Nothing was changed. "
                "Pick an anchor that leaves at least one character of normal text between the equation and the new content, or tell the user.")
    if code == "equation_in_range":
        return ("The text to be changed includes an equation or part of one, so nothing was changed: rewriting it would turn the equation into plain characters. "
                "Change the text before and after the equation in separate calls, with find text that stops short of it. "
                "To remove or replace the equation itself, use word_delete_equation and word_insert_equation.")
    if code == "near_equation":
        where = {"in": "inside another equation", "end": "directly behind another equation",
                 "start": "directly in front of another equation"}.get(detail, "next to another equation")
        return (f"This spot is {where} (possibly one whose deletion still waits for the user's review), and Word would merge the two into one equation. "
                "Nothing was changed. Pick an anchor so that at least one character of normal text lies between the two, or insert that text first with word_insert_text.")
    if code == "equation_unbuilt":
        cleaned, _, read = detail.partition(US)
        state = ("It was taken out again, so the document is unchanged." if cleaned == "1" else
                 "WARNING: it could not be taken out again cleanly. Stop editing this document and tell the user to check that spot.")
        hint = ' It looks like LaTeX: pass it with format="latex".' if "\\" in read else ""
        return (f"Word could not build this formula; part of it stayed raw text: {flat_equation(read)[:200]} {state}{hint} "
                "Check that brackets are balanced and the syntax is right, or write the formula in a simpler form.")
    if code == "equation_failed":
        stage, _, tail = detail.partition(US)
        cleaned, _, msg = tail.partition(US)
        state = ("Nothing was left in the document." if cleaned == "1" else
                 "WARNING: what was written could not be taken out again cleanly. Stop editing this document and tell the user to check that spot.")
        return f"Word reported an error while creating the equation (stage {stage}): {msg[:300]} {state}"
    if code == "no_equation":
        return ("There is no equation directly on that side of the anchor text (only spaces and one or two paragraph marks may lie between them), or it is already deleted. "
                "Read the passage with word_read_document, where equations show up as ⟦…⟧. "
                "Use the normal text right before the equation with position after, or the text right after it with position before.")
    if code == "bad_segments":
        return "Internal error: the parts of this edit overlap. Nothing was changed."
    if code == "badindex":
        return f"Picture index out of range: the document has only {detail} inline pictures. Check with word_list_images first."
    if code == "stale":
        return "The pictures in the document moved in the meantime, so nothing was replaced. Call word_list_images again and retry."
    if code == "image_failed":
        stage, _, msg = detail.partition(US)
        hint = {"start": "Nothing was changed.", "inserted": "The new picture was inserted, but it was not resized and the old one was not deleted; ask the user to check that spot.",
                "resized": "The new picture was inserted and resized, but the old one was not deleted; ask the user to check that spot."}.get(stage, "")
        return f"Word reported an error while replacing the picture (stage {stage}): {msg[:300]} {hint}"
    if code == "insert_image_failed":
        stage, _, msg = detail.partition(US)
        hint = {"start": "Nothing was changed.",
                "marks": "The paragraph mark for the picture was inserted, but the picture itself was not; ask the user to check that spot.",
                "inserted": "The picture was inserted, but it could not be found again to set its size; ask the user to check that spot.",
                "sized": "The picture was inserted and sized."}.get(stage, "")
        return f"Word reported an error while inserting the picture (stage {stage}): {msg[:300]} {hint}"
    if code == "write_failed":
        done, _, msg = detail.partition(US)
        partial = "" if done in ("", "0") else f" {done} part(s) of this edit had already been written; ask the user to check that passage."
        return "Word refused this write: " + msg[:300] + partial
    if code == "exception":
        return "The Word script failed: " + detail[:300]
    return f"Unknown error {code}: {detail[:200]}"


FIELD_REFUSAL = (
    "This edit would rewrite or delete a field (a citation, a cross-reference or a hyperlink) that lies inside the text to replace, so nothing was changed. "
    "Keep the field's visible text (for a citation, its number or label) unchanged and in the same order in replace, or edit the text before and after it in separate calls. "
    "To delete or overwrite the field on purpose, repeat the call with allow_field_changes=true.")


DUPLICATE_REFUSAL = (
    "Two documents with this file name are open in Word at the same time. Word's scripting interface cannot tell them apart reliably, "
    "so nothing was read or changed. Ask the user to close the copy that should not be edited, then retry.")
WRONG_FILE_REFUSAL = (
    "A document with this file name is open in Word, but it is not the file on the allow-list: same name, different location. "
    "Nothing was read or changed. Ask the user to open the allowed file instead, or to update allowed_documents in ~/.word-bridge/config.json on the Mac.")


LOST_REFUSAL = (
    "This document is open, but Word's scripting interface has lost track of it, which happens after two documents with the same file name "
    "were open and one of them was closed. Nothing was read or changed. Ask the user to close this document and open it again.")


def is_location(entry):
    """An allow-list entry that pins one file: a path or a URL. Anything else is a bare file name."""
    return "/" in entry or entry.startswith("~")


def entry_name(entry):
    """The file name an allow-list entry stands for."""
    if "://" in entry:
        return urllib.parse.unquote(entry.rstrip("/").rsplit("/", 1)[-1])
    if is_location(entry):
        return os.path.basename(os.path.expanduser(entry))
    return entry


def same_location(entry, place):
    """Whether an allow-list path or URL and a location reported by Word mean the same file."""
    def norm(text):
        return unicodedata.normalize("NFC", text)
    if not place:
        return False
    if "://" in entry or "://" in place:
        return norm(urllib.parse.unquote(entry)).rstrip("/") == norm(urllib.parse.unquote(place)).rstrip("/")
    wanted = os.path.expanduser(entry)
    try:
        if os.path.exists(wanted) and os.path.exists(place):
            return os.path.samefile(wanted, place)
    except OSError:
        pass
    return norm(os.path.realpath(wanted)) == norm(os.path.realpath(place))


def open_documents():
    """The documents open in Word, as {file name: [locations]}. A name with more than one location is open more than once.
    A location of None marks a document that Word can no longer find by name."""
    rest = run_word("list")
    doc_part, _, win_part = rest.partition(GS)
    counts, by_doc, by_window = {}, {}, {}
    for row in doc_part.split(RS):
        if row:
            name, place, reachable = (row.split(US) + ["", "1"])[:3]
            counts[name] = counts.get(name, 0) + 1
            by_doc.setdefault(name, []).append(place if reachable == "1" else None)
    for row in win_part.split(RS):
        if row:
            name, _, place = row.partition(US)
            if place not in by_window.setdefault(name, []):
                by_window[name].append(place)
    opened = {}
    for name, n in counts.items():
        if n == 1:
            opened[name] = by_doc[name][:1]
        else:
            # By name, Word reports the same document n times; the windows show the real locations
            places = by_window.get(name, [])
            opened[name] = places if len(places) >= n else places + [""] * (n - len(places))
    return opened


def doc_state(name, entries, opened):
    """How the allowed document of this name stands in Word: (state, location). States: closed, duplicate, wrong_file, ok."""
    places = opened.get(name, [])
    if not places:
        return "closed", ""
    if len(places) > 1:
        return "duplicate", ""
    place = places[0]
    if place is None:
        return "lost", ""
    if any(not is_location(e) or same_location(e, place) for e in entries):
        return "ok", place
    return "wrong_file", place


def check_doc(requested):
    """Check a tool's document argument against the allow-list and against what is open in Word.

    Returns (config, document spec for word_ops). The spec carries the location seen now, so that the script
    refuses if a different document of the same name has taken its place by the time it runs."""
    cfg = load_config()
    allowed = cfg.get("allowed_documents", [])
    name = entry_name(requested) if is_location(requested) else requested
    entries = [e for e in allowed if entry_name(e) == name]
    if is_location(requested):
        entries = [e for e in entries if is_location(e) and same_location(e, os.path.expanduser(requested))]
    if not entries:
        names = sorted({entry_name(e) for e in allowed})
        raise ToolError(
            f"Document {requested!r} is not on the allow-list. Allowed documents: {', '.join(names)}. "
            "To add one, ask the user to edit ~/.word-bridge/config.json on the Mac.")
    state, place = doc_state(name, entries, open_documents())
    if state == "closed":
        raise ToolError(explain_error("not_open", ""), "not_open")
    if state == "duplicate":
        raise ToolError(DUPLICATE_REFUSAL, "duplicate_name")
    if state == "wrong_file":
        raise ToolError(WRONG_FILE_REFUSAL, "wrong_file")
    if state == "lost":
        raise ToolError(LOST_REFUSAL, "lost_document")
    return cfg, name + GS + place


def to_word(text):
    """Turn the caller's line breaks into Word paragraph marks."""
    return text.replace("\r\n", "\r").replace("\n", "\r")


def is_word_char(ch):
    return ch.isascii() and (ch.isalnum() or ch == "_")


def tight_diff(old, new):
    """Strip the common prefix and suffix of old and new so the revision covers only what changed; never cut inside an English word or a number."""
    limit = min(len(old), len(new))
    i = 0
    while i < limit and old[i] == new[i]:
        i += 1
    while i > 0 and (
        (i < len(old) and is_word_char(old[i - 1]) and is_word_char(old[i]))
        or (i < len(new) and is_word_char(new[i - 1]) and is_word_char(new[i]))
    ):
        i -= 1
    j = 0
    while j < limit - i and old[len(old) - 1 - j] == new[len(new) - 1 - j]:
        j += 1
    while j > 0 and (
        (len(old) - j - 1 >= 0 and is_word_char(old[len(old) - j - 1]) and is_word_char(old[len(old) - j]))
        or (len(new) - j - 1 >= 0 and is_word_char(new[len(new) - j - 1]) and is_word_char(new[len(new) - j]))
    ):
        j -= 1
    return old[:i], old[i:len(old) - j], new[i:len(new) - j]


# word_ops.applescript wraps the text of each equation in these two characters
EQ_OPEN, EQ_CLOSE = "\x11", "\x12"
EQUATION_AS_ANCHOR = (
    "Text inside ⟦ ⟧ is an equation shown in flattened form, and the brackets are not in the document, so it cannot be used as {}. "
    "Use normal text next to the equation instead. To change an equation, remove it with word_delete_equation and insert a new one with word_insert_equation.")


# Marking the equations costs Word four requests each, so it is done for documents with at most this many,
# and the result is kept for as long as the document's text stays the same.
EQUATION_MARK_LIMIT = 40
marked_cache = {}


def read_doc(name):
    """The document's state and text. In a document with few enough equations, each one's text is wrapped in EQ_OPEN and EQ_CLOSE."""
    rest = run_word("read", name)
    tracking, n_rev, n_com, saved, n_math, n_marked, text = rest.split(US, 6)
    if 0 < int(n_math) <= EQUATION_MARK_LIMIT:
        digest = hashlib.sha1(text.encode("utf-8", "surrogatepass")).hexdigest()
        cached = marked_cache.get(name)
        if cached and cached[0] == digest:
            n_marked, text = cached[1], cached[2]
        else:
            rest = run_word("read", name, EQUATION_MARK_LIMIT)
            tracking, n_rev, n_com, saved, n_math, n_marked, text = rest.split(US, 6)
            plain = text.replace(EQ_OPEN, "").replace(EQ_CLOSE, "")
            marked_cache[name] = (hashlib.sha1(plain.encode("utf-8", "surrogatepass")).hexdigest(), n_marked, text)
    return {
        "tracking": tracking == "true",
        "revisions": int(n_rev),
        "comments": int(n_com),
        "saved": saved == "true",
        "equations": int(n_math),
        "equations_marked": int(n_marked),
        "text": text,
    }


def show_equations(text):
    """The text with every equation made readable: ⟦ ⟧ around it, and the paragraph marks Word reports at its structure boundaries turned into spaces.
    Same length as text, so a position in one is a position in the other."""
    out, inside = [], False
    for ch in text:
        if ch == EQ_OPEN:
            inside = True
            out.append("⟦")
        elif ch == EQ_CLOSE:
            inside = False
            out.append("⟧")
        elif inside and ch == "\r":
            out.append(" ")
        else:
            out.append(ch)
    return "".join(out)


def tidy_equations(text):
    """Collapse the runs of spaces inside ⟦ ⟧."""
    return re.sub(r"⟦([^⟧]*)⟧", lambda m: "⟦" + " ".join(m.group(1).split()) + "⟧", text)


def flat_equation(raw):
    """One equation's text the way it is shown to the model."""
    return "⟦" + " ".join(raw.replace("\r", " ").split()) + "⟧"


def plain_only(text, what):
    """Refuse find or anchor text copied from the ⟦ ⟧ display of an equation."""
    if "⟦" in text or "⟧" in text:
        raise ToolError(EQUATION_AS_ANCHOR.format(what))
    return text


def paragraphs_of(text):
    paras = text.split("\r")
    if paras and paras[-1] == "":
        paras.pop()
    return paras


# ---------------------------------------------------------------- Tools

def tool_list_documents(args):
    cfg = load_config()
    allowed = cfg.get("allowed_documents", [])
    opened = open_documents()
    notes = {"closed": "not open", "ok": "open in Word",
             "duplicate": "open more than once under this name; the user has to close one copy before it can be read or edited",
             "wrong_file": "a document of this name is open, but it is a different file from the allowed one",
             "lost": "open, but Word's scripting interface has lost track of it; the user has to close it and open it again"}
    lines = ["Allowed documents and their state:"]
    for name in dict.fromkeys(entry_name(e) for e in allowed):
        state, _ = doc_state(name, [e for e in allowed if entry_name(e) == name], opened)
        lines.append(f"- {name}: {notes[state]}")
    return "\n".join(lines)


def tool_read_document(args):
    name = args["document"]
    _, spec = check_doc(name)
    start = max(1, int(args.get("start_paragraph", 1)))
    count = max(1, min(200, int(args.get("max_paragraphs", 40))))
    info = read_doc(spec)
    paras = paragraphs_of(tidy_equations(show_equations(info["text"])))
    chunk = paras[start - 1:start - 1 + count]
    equations = ""
    if info["equations_marked"]:
        equations = (f"It has {info['equations']} equation(s), shown as ⟦…⟧ with the layout flattened; "
                     "do not use that text or the brackets as find or anchor. ")
    elif info["equations"]:
        equations = (f"It has {info['equations']} equations. They are not grouped here: each reads as short fragments on lines of their own "
                     "(the paragraph numbers count those lines too). Do not use such fragments as find or anchor. ")
    head = (f"Document {name}: {len(paras)} paragraphs, {info['revisions']} pending revisions, {info['comments']} comments, "
            f"{'saved' if info['saved'] else 'has unsaved changes'}. {equations}"
            f"Paragraphs {start}–{start + len(chunk) - 1} follow (tracked deletions are not included):")
    body = "\n".join(f"[{start + i}] {p}" for i, p in enumerate(chunk))
    tail = "" if start - 1 + count >= len(paras) else f"\n… {len(paras) - (start - 1 + count)} more paragraphs follow; continue with start_paragraph."
    return head + "\n" + body + tail


def tool_find_text(args):
    name = args["document"]
    _, spec = check_doc(name)
    query = plain_only(to_word(args["query"]), "a query")
    if not query:
        raise ToolError("query must not be empty.")
    ctx = max(0, min(300, int(args.get("context_chars", 60))))
    max_results = max(1, min(50, int(args.get("max_results", 20))))
    text = read_doc(spec)["text"]
    shown = show_equations(text)
    hits, pos = [], text.find(query)
    while pos != -1:
        hits.append(pos)
        pos = text.find(query, pos + len(query))
    if not hits:
        return f"This text was not found in the current content of {name}."
    lines = [f"Found {len(hits)} occurrence(s) in {name}:"]
    for idx, pos in enumerate(hits[:max_results], 1):
        para_no = shown.count("\r", 0, pos) + 1
        before = shown[max(0, pos - ctx):pos].replace("\r", "⏎")
        after = shown[pos + len(query):pos + len(query) + ctx].replace("\r", "⏎")
        inside = " (inside an equation, where text cannot be edited)" if text.rfind(EQ_OPEN, 0, pos) > text.rfind(EQ_CLOSE, 0, pos) else ""
        lines.append(f"{idx}. paragraph {para_no}{inside}: …{before}«{shown[pos:pos + len(query)].replace(chr(13), '⏎')}»{after}…")
    if len(hits) > max_results:
        lines.append(f"(showing the first {max_results} only)")
    return "\n".join(lines)


def split_around_fields(find, replace, fields):
    """Split the change from find to replace into parts that leave the fields inside find untouched.

    fields: (visible text between the start of find and the field's result, the result text) for each field.
    Returns a list of (prefix, old, new), or None when replace does not keep every field's text in place."""
    spans = []
    for lead, shown in fields:
        a, b = len(lead), len(lead) + len(shown)
        if not shown or find[:a] != lead or find[a:b] != shown or (spans and a < spans[-1][1]):
            return None
        spans.append((a, b))
    blocks = difflib.SequenceMatcher(None, find, replace, autojunk=False).get_matching_blocks()
    mapped = []
    for a, b in spans:
        hit = next((blk for blk in blocks if blk.a <= a and b <= blk.a + blk.size), None)
        if hit is None:
            return None
        new_a = hit.b + (a - hit.a)
        mapped.append((a, b, new_a, new_a + (b - a)))
    mapped.append((len(find), len(find), len(replace), len(replace)))
    segments = []
    old_at = new_at = 0
    for a, b, new_a, new_b in mapped:
        if new_a < new_at:
            return None
        old_piece, new_piece = find[old_at:a], replace[new_at:new_a]
        if old_piece != new_piece:
            lead, middle_old, middle_new = tight_diff(old_piece, new_piece)
            segments.append((find[:old_at] + lead, middle_old, middle_new))
        old_at, new_at = b, new_b
    return segments or None


def run_edit(spec, find, segments, occurrence, cfg, expect_after, allow_fields):
    flat = [part for seg in segments for part in seg]
    rest = run_word("edit", spec, find, occurrence, cfg.get("author", "Claude"), "1" if allow_fields else "0",
                    expect_after, len(segments), *flat)
    n, positions, n_rev, post, ctx_a, ctx_b = rest.split(US, 5)
    return {"positions": [[int(x) for x in pair.split("-")] for pair in positions.split(",") if pair],
            "revisions": int(n_rev), "verified": post == "ok", "before": ctx_a, "after": ctx_b}


def apply_edit(spec, find, replace, segments, occurrence, cfg, kind, allow_fields=False):
    """Write the segments as tracked changes. Fields are protected first; allow_fields is only used when that fails."""
    kept_fields = 0
    try:
        res = run_edit(spec, find, segments, occurrence, cfg, replace, False)
    except ToolError as exc:
        if exc.code == "field_in_range":
            fields = [tuple((row.split(GS) + [""])[:2]) for row in exc.detail.split(RS) if row]
            split = split_around_fields(find, replace, fields)
            if split:
                segments, kept_fields = split, len(fields)
                res = run_edit(spec, find, segments, occurrence, cfg, replace, False)
            elif allow_fields:
                res = run_edit(spec, find, segments, occurrence, cfg, replace, True)
            else:
                raise
        elif exc.code == "in_field" and allow_fields:
            res = run_edit(spec, find, segments, occurrence, cfg, replace, True)
        else:
            raise
    name, _, place = spec.partition(GS)
    audit({"tool": kind, "document": name, "location": place, "find": find, "occurrence": occurrence,
           "changes": [{"deleted": old, "inserted": new, "position": pos}
                       for (_, old, new), pos in zip(segments, res["positions"])],
           "verified": res["verified"]})
    res["segments"] = segments
    res["kept_fields"] = kept_fields
    return res


def visible(text):
    return text.replace("\r", "⏎")


def readback_note(res, new_text):
    """What the passage reads like after the write, or a warning when the read-back did not match."""
    if not res["verified"]:
        return ("\nWARNING: the change was written, but when the document was read back its text did not match what this edit should have produced. "
                "The change may have landed in the wrong place, or the user may have been typing at the same moment. "
                "Stop editing this document, look for the new text with word_find_text, and tell the user.")
    shown = new_text if len(new_text) <= 320 else new_text[:150] + " … " + new_text[-150:]
    return f"\nVerified by reading the document back. The passage now reads: …{visible(res['before'])}«{visible(shown)}»{visible(res['after'])}…"


def tool_replace_text(args):
    name = args["document"]
    cfg, spec = check_doc(name)
    find = plain_only(to_word(args["find"]), "find text")
    replace = plain_only(to_word(args.get("replace", "")), "replacement text")
    occurrence = max(0, int(args.get("occurrence", 0)))
    allow_fields = bool(args.get("allow_field_changes", False))
    if not find:
        raise ToolError("find must not be empty. Use word_insert_text to insert text.")
    if find == replace:
        raise ToolError("find and replace are identical, so there is nothing to change.")
    prefix, middle_old, middle_new = tight_diff(find, replace)
    try:
        res = apply_edit(spec, find, replace, [(prefix, middle_old, middle_new)], occurrence, cfg, "replace_text", allow_fields)
    except ToolError as exc:
        # If verification fails on the tightened range, fall back once to replacing the whole match
        if exc.code != "verify_failed" or (prefix == "" and middle_old == find):
            raise
        res = apply_edit(spec, find, replace, [("", find, replace)], occurrence, cfg, "replace_text", allow_fields)
    segments = res["segments"]
    if len(segments) == 1:
        _, middle_old, middle_new = segments[0]
        what = "Deleted" if middle_new == "" else ("Inserted" if middle_old == "" else "Replaced")
        head = f"{what} as a tracked change. Deleted: {middle_old!r}; inserted: {middle_new!r}."
    else:
        parts = "; ".join(f"({i}) deleted {old!r}, inserted {new!r}" for i, (_, old, new) in enumerate(segments, 1))
        head = (f"Changed {len(segments)} separate pieces as tracked changes, leaving the {res['kept_fields']} field(s) "
                f"(citations or links) between them untouched: {parts}.")
    return (f"{head} The document now has {res['revisions']} pending revisions for the user to review."
            + readback_note(res, replace))


def tool_insert_text(args):
    name = args["document"]
    cfg, spec = check_doc(name)
    anchor = plain_only(to_word(args["anchor"]), "an anchor")
    text = plain_only(to_word(args["text"]), "text to insert")
    where = args.get("position", "after")
    occurrence = max(0, int(args.get("occurrence", 0)))
    if not anchor or not text:
        raise ToolError("anchor and text must not be empty.")
    if where not in ("after", "before"):
        raise ToolError("position must be after or before.")
    prefix = anchor if where == "after" else ""
    now_reads = anchor + text if where == "after" else text + anchor
    res = apply_edit(spec, anchor, now_reads, [(prefix, "", text)], occurrence, cfg, "insert_text")
    return (f"Inserted as a tracked change {'after' if where == 'after' else 'before'} the anchor text: {text!r}. "
            f"The document now has {res['revisions']} pending revisions." + readback_note(res, now_reads))


def tool_add_comment(args):
    name = args["document"]
    cfg, spec = check_doc(name)
    anchor = plain_only(to_word(args["anchor"]), "an anchor")
    comment = args["comment"]
    occurrence = max(0, int(args.get("occurrence", 0)))
    if not anchor or not comment:
        raise ToolError("anchor and comment must not be empty.")
    rest = run_word("comment", spec, anchor, occurrence, comment, cfg.get("author", "Claude"))
    _, n_com = rest.split(US)
    audit({"tool": "add_comment", "document": name, "location": spec.partition(GS)[2], "anchor": anchor, "comment": comment, "occurrence": occurrence})
    return f"Comment added on that text. The document now has {n_com} comments."


FORMAT_FLAGS = ("bold", "italic", "underline", "superscript", "subscript")
HIGHLIGHTS = ("yellow", "bright green", "turquoise", "pink", "blue", "red", "dark blue", "teal", "green", "violet",
              "dark red", "dark yellow", "gray50", "gray25", "black")


def as_flag(key, value):
    if isinstance(value, bool):
        return value
    if isinstance(value, str) and value.strip().lower() in ("true", "false"):
        return value.strip().lower() == "true"
    raise ToolError(f"{key} must be true or false.")


def parse_format(args):
    """The formatting to apply, as an ordered list of (key, value for word_ops, wanted read-back, description)."""
    props = []
    for key in FORMAT_FLAGS:
        if args.get(key) is not None:
            on = as_flag(key, args[key])
            props.append((key, "1" if on else "0", "1" if on else "0", f"{key} {'on' if on else 'off'}"))
    if args.get("superscript") is True and args.get("subscript") is True:
        raise ToolError("Text cannot be superscript and subscript at once; set only one of them.")
    if args.get("color") is not None:
        raw = str(args["color"]).strip()
        if raw.lower() in ("auto", "automatic"):
            props.append(("color", "auto", "auto", "automatic font colour"))
        else:
            m = re.fullmatch(r"#?([0-9A-Fa-f]{6})", raw)
            if not m:
                raise ToolError('color must be a hex RGB value such as "#C00000", or "auto" for the automatic colour.')
            rgb = [int(m.group(1)[i:i + 2], 16) for i in (0, 2, 4)]
            # Word's scripting interface takes 16-bit channels: 0-255 values would come out as black
            wide = ",".join(str(v * 257) for v in rgb)
            props.append(("color", wide, wide, f"font colour #{m.group(1).upper()}"))
    if args.get("highlight") is not None:
        raw = " ".join(str(args["highlight"]).strip().lower().replace("_", " ").replace("-", " ").split()).replace("grey", "gray")
        raw = raw.replace("gray 50", "gray50").replace("gray 25", "gray25")
        if raw in ("none", "no", "off", "no highlight", "remove"):
            props.append(("highlight", "none", "none", "highlight removed"))
        elif raw in HIGHLIGHTS:
            props.append(("highlight", raw, raw, f"{raw} highlight"))
        else:
            raise ToolError("highlight must be one of: " + ", ".join(HIGHLIGHTS) + ', or "none" to remove it.')
    if not props:
        raise ToolError("Give at least one of bold, italic, underline, superscript, subscript, color or highlight.")
    return props


def tool_format_text(args):
    name = args["document"]
    cfg, spec = check_doc(name)
    find = plain_only(to_word(args["find"]), "find text")
    target = plain_only(to_word(args.get("target") or ""), "target text") or find
    occurrence = max(0, int(args.get("occurrence", 0)))
    allow_fields = bool(args.get("allow_field_changes", False))
    if not find.strip():
        raise ToolError("find must not be empty.")
    if target not in find:
        raise ToolError("target must be a piece of find, matching character for character.")
    if find.count(target) > 1:
        raise ToolError(f"target occurs {find.count(target)} times inside find, so it is unclear which to format. "
                        "Shorten find, or let it end right after the piece you mean.")
    props = parse_format(args)
    prefix = find[:find.index(target)]
    rest = run_word("format", spec, find, occurrence, cfg.get("author", "Claude"), "1" if allow_fields else "0",
                    prefix, target, len(props), *[f"{key}={value}" for key, value, _, _ in props])
    _, span, nr0, nr1, same, checks, already, had_rev, has_rev, ctx_a, ctx_b = rest.split(US, 10)
    already = [key for key in already.split(GS) if key]
    applied = [prop for prop in props if prop[0] not in already]
    seen = dict((item.split("=", 1) + [""])[:2] for item in checks.split(GS) if item)
    wrong = [f"{key}: wanted {wanted}, Word reports {seen.get(key, 'nothing')}" for key, _, wanted, _ in applied if seen.get(key) != wanted]
    untracked = bool(applied) and not has_rev and not had_rev
    verified = same == "1" and not wrong and not untracked
    audit({"tool": "format_text", "document": name, "location": spec.partition(GS)[2], "find": find, "target": target,
           "occurrence": occurrence, "format": {key: value for key, value, _, _ in applied}, "already": already,
           "position": [int(x) for x in span.split("-")], "verified": verified})
    if not applied:
        return (f"Nothing was changed: {target!r} already has this formatting ("
                + ", ".join(desc for _, _, _, desc in props) + ").")
    lines = [f"Formatted {target!r} as a tracked formatting change: " + ", ".join(desc for _, _, _, desc in applied)
             + ". The text itself was not changed."]
    if already:
        lines.append("Already so, and left as it was: " + ", ".join(desc for key, _, _, desc in props if key in already) + ".")
    if has_rev == "revision insert":
        lines.append(f"Word recorded it as a tracked change (the text is itself a pending insertion). The document has {nr1} pending revisions.")
    elif has_rev:
        lines.append(f"Word shows it as a formatting change (merged with any earlier formatting change by the same author on this text). "
                     f"The document has {nr1} pending revisions.")
    elif had_rev:
        lines.append("This brought the formatting back to what it was before an earlier formatting change by the same author, "
                     f"so Word dropped that change. The document has {nr1} pending revisions.")
    else:
        lines.append("WARNING: Word applied the formatting but did not record it as a tracked change, which means the option "
                     "'Track formatting' is off in the user's Word (Review > Track Changes options). The change is NOT tracked. "
                     "Stop formatting and tell the user.")
    if same != "1":
        lines.append("WARNING: the document's text read back differently from before, although only formatting should have changed. "
                     "Stop editing this document and tell the user.")
    if wrong:
        lines.append("WARNING: Word does not report the requested formatting on that text (" + "; ".join(wrong) + "). "
                     "Part of it may have been applied. Stop editing this document and tell the user.")
    if verified:
        shown = visible(prefix) + "«" + visible(target) + "»" + visible(find[len(prefix) + len(target):])
        lines.append(f"Verified by reading the formatting back from Word. The passage reads: …{visible(ctx_a)}{shown}{visible(ctx_b)}…")
    return "\n".join(lines)


def tool_list_changes(args):
    name = args["document"]
    _, spec = check_doc(name)
    max_items = max(1, min(300, int(args.get("max_items", 100))))
    rest = run_word("revisions", spec, max_items)
    head, _, body = rest.partition(RS)
    n_rev, n_com = head.split(US)
    rev_part, _, com_part = body.partition(GS)
    kinds = {"revision insert": "inserted", "revision delete": "deleted", "revision property": "formatted",
             "revision paragraph property": "paragraph formatted"}
    lines = [f"Document {name}: {n_rev} pending revisions, {n_com} comments."]
    if rev_part:
        lines.append("Revisions:")
        for i, row in enumerate(rev_part.split(RS), 1):
            kind, author, text = (row.split(US) + ["", "", ""])[:3]
            lines.append(f"{i}. [{kinds.get(kind, kind)}] {author}: {text.replace(chr(13), '⏎')[:200]}")
    if com_part:
        lines.append("Comments:")
        for i, row in enumerate(com_part.split(RS), 1):
            author, scope, text = (row.split(US) + ["", "", ""])[:3]
            lines.append(f"{i}. {author} on “{scope.replace(chr(13), '⏎')[:60]}”: {text.replace(chr(13), ' ')[:300]}")
    return "\n".join(lines)


def png_info(data):
    """Read (width, height, dpi) from PNG bytes; dpi is None when it is not recorded. Returns None when the data is not a PNG."""
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    width = height = dpi = None
    pos = 8
    while pos + 8 <= len(data):
        length, kind = struct.unpack(">I4s", data[pos:pos + 8])
        body = data[pos + 8:pos + 8 + length]
        if kind == b"IHDR":
            width, height = struct.unpack(">II", body[:8])
        elif kind == b"pHYs" and len(body) == 9:
            x_ppu, _, unit = struct.unpack(">IIB", body)
            dpi = round(x_ppu * 0.0254) if unit == 1 else None
        elif kind in (b"IDAT", b"IEND"):
            break
        pos += 12 + length
    return (width, height, dpi) if width else None


class _OneImageHandler(http.server.BaseHTTPRequestHandler):
    """Answer exactly one path, which carries a random token, and hand Word the image held in memory."""

    def _answer(self, with_body):
        if self.path != self.server.image_path:
            self.send_error(404)
            return
        self.send_response(200)
        self.send_header("Content-Type", "image/png")
        self.send_header("Content-Length", str(len(self.server.image_data)))
        self.end_headers()
        if with_body:
            self.wfile.write(self.server.image_data)

    def do_GET(self):
        self._answer(True)

    def do_HEAD(self):
        self._answer(False)

    def log_message(self, *args):
        pass


@contextlib.contextmanager
def serve_image(data):
    """For the duration of one call, serve the image to Word from a temporary port on the loopback interface.

    Word is sandboxed and cannot read arbitrary files, and this server may not write into Word's own container;
    letting Word fetch the image from 127.0.0.1 avoids file permissions on both sides and needs no extra consent.
    The path carries a one-time random token, and the listener is closed as soon as the call returns.
    """
    server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), _OneImageHandler)
    server.image_path = "/" + secrets.token_urlsafe(24) + "/image.png"
    server.image_data = data
    worker = threading.Thread(target=server.serve_forever, daemon=True)
    worker.start()
    try:
        yield f"http://127.0.0.1:{server.server_address[1]}{server.image_path}"
    finally:
        server.shutdown()
        server.server_close()


def pt_to_cm(value):
    return float(str(value).replace(",", ".")) / 72 * 2.54


def clean_context(text):
    return text.replace("\r", "⏎").replace("\x07", " ").replace("\x01", "").strip()


def list_images(spec):
    rest = run_word("images", spec)
    head, _, body = rest.partition(RS)
    n_inline, n_floating = (int(x) for x in head.split(US)[:2])
    images = []
    for row in (body.split(RS) if body else []):
        f = (row.split(US) + [""] * 8)[:8]
        images.append({"index": int(f[0]), "kind": f[1], "width_cm": pt_to_cm(f[2]), "height_cm": pt_to_cm(f[3]),
                       "start": int(f[4]), "deleted": f[5] == "0", "above": f[6], "below": f[7]})
    return n_inline, n_floating, images


def tool_list_images(args):
    name = args["document"]
    _, spec = check_doc(name)
    n_inline, n_floating, images = list_images(spec)
    lines = [f"Document {name}: {n_inline} inline pictures" + (f", plus {n_floating} floating pictures (cannot be replaced)" if n_floating else "") + "."]
    for img in images:
        state = " (tracked-deleted, waiting for the user to accept)" if img["deleted"] else ""
        above = clean_context(img["above"])[-70:]
        below = clean_context(img["below"]).lstrip("/⏎ ")[:110]
        lines.append(f"#{img['index']}{state} displayed at {img['width_cm']:.2f} × {img['height_cm']:.2f} cm\n"
                     f"    text above: …{above}\n    text below: {below}…")
    if images:
        lines.append("Picture indexes change after a replacement; list them again before each one.")
    return "\n".join(lines)


COMPRESSION_NOTE = (
    "Tell the user: unless picture compression is turned off for this document, Word downsamples pictures to about 220 ppi when it saves. "
    "To keep the full resolution, tick “Do not compress images in file” under Word > Preferences > Edit > Image Size and Quality.")


def image_from_call(args):
    """The PNG that client.py attached to the call: (bytes, width in pixels, height in pixels, dpi or None)."""
    data_b64 = args.get("image_data")
    if not data_b64:
        raise ToolError("This call carried no image data. The image is read by client.py on the remote side and sent with the call; make sure client.py on the remote host is up to date.")
    try:
        data = base64.b64decode(data_b64, validate=True)
    except (ValueError, TypeError):
        raise ToolError("The image data is corrupt and could not be decoded.")
    if len(data) > MAX_IMAGE_BYTES:
        raise ToolError(f"The image is too large ({len(data) / 1e6:.0f} MB); the limit is {MAX_IMAGE_BYTES // (1024 * 1024)} MB.")
    info = png_info(data)
    if info is None:
        raise ToolError("The data received is not a PNG. Provide a PNG, or a PDF for the remote side to render to PNG.")
    return (data,) + info


def tool_insert_image(args):
    name = args["document"]
    cfg, spec = check_doc(name)
    anchor = plain_only(to_word(args.get("anchor") or ""), "an anchor")
    where = args.get("position", "before")
    occurrence = max(0, int(args.get("occurrence", 0)))
    own_paragraph = bool(args.get("own_paragraph", True))
    if not anchor:
        raise ToolError("anchor must not be empty: give a piece of existing text next to where the picture should go, for example the start of its caption.")
    if where not in ("after", "before"):
        raise ToolError("position must be before or after.")
    try:
        width_cm = float(args.get("width_cm") or 0)
    except (TypeError, ValueError):
        raise ToolError("width_cm must be a number.")
    if width_cm and not 0.5 <= width_cm <= 55:
        raise ToolError("width_cm must be between 0.5 and 55.")
    data, px_w, px_h, dpi = image_from_call(args)
    with serve_image(data) as url:
        rest = run_word("insertimage", spec, anchor, occurrence, where, url, cfg.get("author", "Claude"),
                        f"{width_cm * 72 / 2.54:.2f}", "1" if own_paragraph else "0", timeout=240)
    index, nat_w, _, new_w, new_h, n_rev, post, n_lead, n_trail, ctx_a, ctx_b = rest.split(US, 10)
    verified = post == "ok"
    audit({"tool": "insert_image", "document": name, "location": spec.partition(GS)[2], "anchor": anchor, "where": where,
           "index": int(index), "image": args.get("image_name"), "source": args.get("image_path"), "bytes": len(data),
           "pixels": [px_w, px_h], "dpi": dpi, "verified": verified})
    note = args.get("image_note") or ""
    fitted = "" if width_cm or pt_to_cm(new_w) >= pt_to_cm(nat_w) - 0.02 else " It was scaled down to fit the width of the text area."
    placing = "in a paragraph of its own" if own_paragraph else "inline with the text"
    if verified:
        check = (f"Verified by reading the document back. Around the picture (shown as «/») the text now reads: "
                 f"…{visible(ctx_a)}{'⏎' * int(n_lead)}«/»{'⏎' * int(n_trail)}{visible(ctx_b)}…")
    else:
        check = ("WARNING: the picture was inserted, but when the document was read back its text did not match what this insertion should have produced. "
                 "It may have landed in the wrong place, or the user may have been typing at the same moment. "
                 "Stop editing this document, check with word_list_images, and tell the user.")
    return (f"Inserted a new picture (now #{index}) as a tracked change {where} the anchor text, {placing}.\n"
            f"New image: {px_w} × {px_h} pixels, {str(dpi) + ' dpi' if dpi else 'no dpi recorded'}. {note}\n"
            f"Displayed size: {pt_to_cm(new_w):.2f} × {pt_to_cm(new_h):.2f} cm.{fitted} The document now has {n_rev} pending revisions.\n"
            f"{check}\n{COMPRESSION_NOTE}")


def tool_replace_image(args):
    name = args["document"]
    cfg, spec = check_doc(name)
    data, px_w, px_h, dpi = image_from_call(args)

    n_inline, _, images = list_images(spec)
    live = [img for img in images if not img["deleted"]]
    index = int(args.get("image_index") or 0)
    near = plain_only(to_word(args.get("near_text") or ""), "near_text")
    if index and near:
        raise ToolError("Give either image_index or near_text, not both.")
    if index:
        target = next((img for img in images if img["index"] == index), None)
        if target is None:
            raise ToolError(f"Picture index out of range: the document has only {n_inline} inline pictures.")
        if target["deleted"]:
            raise ToolError("This picture is already tracked-deleted (waiting for the user to accept) and cannot be replaced again. Use word_list_images to confirm which one you mean.")
    elif near:
        side = args.get("side", "above")
        if side not in ("above", "below"):
            raise ToolError("side must be above (the picture is above the anchor text) or below (the picture is below it).")
        rest = run_word("locate", spec, near, max(0, int(args.get("occurrence", 0))))
        anchor_pos = int(rest.split(US)[1])
        if side == "above":
            candidates = [img for img in live if img["start"] < anchor_pos]
            target = max(candidates, key=lambda img: img["start"]) if candidates else None
        else:
            candidates = [img for img in live if img["start"] >= anchor_pos]
            target = min(candidates, key=lambda img: img["start"]) if candidates else None
        if target is None:
            raise ToolError(f"No picture was found {'above' if side == 'above' else 'below'} the anchor text. Use word_list_images to see where the pictures are.")
    else:
        raise ToolError("Say which picture to replace with image_index or near_text.")

    with serve_image(data) as url:
        rest = run_word("replaceimage", spec, target["index"], target["start"], url, cfg.get("author", "Claude"), timeout=240)
    old_w, old_h, _, _, new_w, new_h, n_rev = rest.split(US)
    audit({"tool": "replace_image", "document": name, "location": spec.partition(GS)[2], "index": target["index"], "image": args.get("image_name"),
           "source": args.get("image_path"), "bytes": len(data), "pixels": [px_w, px_h], "dpi": dpi})
    note = args.get("image_note") or ""
    below = clean_context(target["below"]).lstrip("/⏎ ")[:60]
    return (f"Replaced picture #{target['index']} as a tracked change (text below it: {below}…).\n"
            f"New image: {px_w} × {px_h} pixels, {str(dpi) + ' dpi' if dpi else 'no dpi recorded'}. {note}\n"
            f"Displayed size: {pt_to_cm(old_w):.2f} × {pt_to_cm(old_h):.2f} cm → {pt_to_cm(new_w):.2f} × {pt_to_cm(new_h):.2f} cm (width kept from the old picture, height from the new image's proportions).\n"
            f"The old picture stays as a tracked deletion until the user accepts it. The document now has {n_rev} pending revisions.\n"
            + COMPRESSION_NOTE)


def tool_insert_equation(args):
    name = args["document"]
    cfg, spec = check_doc(name)
    source = (args.get("equation") or "").strip()
    fmt = args.get("format", "latex")
    anchor = plain_only(to_word(args.get("anchor") or ""), "an anchor")
    where = args.get("position", "after")
    occurrence = max(0, int(args.get("occurrence", 0)))
    own_paragraph = bool(args.get("own_paragraph", False))
    if not source:
        raise ToolError("equation must not be empty.")
    if not anchor:
        raise ToolError("anchor must not be empty: give a piece of existing normal text next to where the equation should go.")
    if where not in ("after", "before"):
        raise ToolError("position must be after or before.")
    if fmt not in ("latex", "unicodemath"):
        raise ToolError('format must be "latex" or "unicodemath".')
    try:
        linear = equation.latex_to_unicodemath(source) if fmt == "latex" else equation.check_unicodemath(source)
    except equation.MathError as exc:
        raise ToolError(f"The formula could not be converted, so nothing was changed. {exc}")
    # Characters that only stay in an equation's text when Word failed to build part of it
    unbuilt = equation.LEFTOVER_CHARS + "\\" + "".join(ch for ch in '"^_' if "\\" + ch not in linear)
    rest = run_word("insertequation", spec, anchor, occurrence, where, linear, cfg.get("author", "Claude"),
                    "1" if own_paragraph else "0", unbuilt)
    n_math, n_rev, post, n_lead, n_trail, eq_read, ctx_a, ctx_b = rest.split(US, 7)
    audit({"tool": "insert_equation", "document": name, "location": spec.partition(GS)[2], "anchor": anchor, "where": where,
           "format": fmt, "source": source, "linear": linear, "own_paragraph": own_paragraph, "verified": post == "ok"})
    placing = "in a paragraph of its own, as a display equation" if own_paragraph else "inline with the text"
    if post == "ok":
        check = (f"Verified by reading the document back. The passage now reads: "
                 f"…{visible(ctx_a)}{'⏎' * int(n_lead)}{flat_equation(eq_read)}{'⏎' * int(n_trail)}{visible(ctx_b)}…")
    elif post == "merged":
        check = ("WARNING: the equation was written, but the number of equations in the document did not go up by one, "
                 "so it may have merged with a neighbouring equation. Stop editing this document and tell the user to check that spot.")
    else:
        check = ("WARNING: the equation was inserted, but when the document was read back its text did not match what this insertion should have produced. "
                 "It may have landed in the wrong place, or the user may have been typing at the same moment. "
                 "Stop editing this document and tell the user.")
    return (f"Inserted an equation as a tracked change {where} the anchor text, {placing}.\n"
            f"Word built it from this linear form: {linear}\n"
            f"{check}\n"
            f"The document now has {n_rev} pending revisions and {n_math} equation(s). "
            "The read-back shows where the equation is, not how it looks: tell the user which formula you inserted there.")


def tool_delete_equation(args):
    name = args["document"]
    cfg, spec = check_doc(name)
    anchor = plain_only(to_word(args.get("anchor") or ""), "an anchor")
    where = args.get("position", "after")
    occurrence = max(0, int(args.get("occurrence", 0)))
    if not anchor:
        raise ToolError("anchor must not be empty: give the normal text right before the equation (position after) or right after it (position before).")
    if where not in ("after", "before"):
        raise ToolError("position must be after or before.")
    rest = run_word("deleteequation", spec, anchor, occurrence, where, cfg.get("author", "Claude"))
    n_before, n_after, n_rev, post, drop_mark, eq_read, ctx_a, ctx_b = rest.split(US, 7)
    audit({"tool": "delete_equation", "document": name, "location": spec.partition(GS)[2], "anchor": anchor, "where": where,
           "equation_text": eq_read, "verified": post == "ok"})
    if int(n_after) < int(n_before):
        how = "It was a pending insertion by the same author, so it is gone without leaving a revision."
    else:
        how = ("It stays in the document as a tracked deletion until the user accepts it. Until then a new equation cannot go in exactly that spot, "
               "only with some normal text in between.")
    mark = " Its paragraph mark went with it, since the equation filled the paragraph." if drop_mark == "1" else ""
    if post == "ok":
        check = f"Verified by reading the document back. The passage now reads: …{visible(ctx_a)}«»{visible(ctx_b)}…"
    else:
        check = ("WARNING: the equation was deleted, but when the document was read back its text did not match what this deletion should have produced. "
                 "Stop editing this document and tell the user.")
    return (f"Deleted the equation {flat_equation(eq_read)} {where} the anchor text.{mark} {how}\n{check}\n"
            f"The document now has {n_rev} pending revisions.")


_font_cache = {"time": 0.0, "names": {}}


def word_fonts():
    """Word's font names, keyed by lower case; asked from Word at most every ten minutes."""
    if time.time() - _font_cache["time"] > 600 or not _font_cache["names"]:
        names = [n for n in run_word("fontnames").split(RS) if n]
        _font_cache["names"] = {n.lower(): n for n in names}
        _font_cache["time"] = time.time()
    return _font_cache["names"]


def is_math_font(name):
    # A font with a MATH table: Cambria Math, STIX Two Math, Latin Modern Math, DejaVu Math TeX Gyre, Noto Sans Math and the like
    return re.search(r"\bMath\b", name, re.IGNORECASE) is not None


EQ_STATUS = {"changed": "changed", "already": "already so, left as it was", "would_change": "would change",
             "other_font": "not in that font, left as it was", "deleted": "a tracked deletion, left as it was",
             "check_failed": "CHECK FAILED"}


def tool_format_equation(args):
    name = args["document"]
    cfg, spec = check_doc(name)
    every = bool(args.get("all_equations", False))
    anchor = plain_only(to_word(args.get("anchor") or ""), "an anchor")
    where = args.get("position", "after")
    occurrence = max(0, int(args.get("occurrence", 0)))
    dry_run = bool(args.get("dry_run", False))
    only_font = " ".join(str(args.get("only_font") or "").split())
    if every == bool(anchor):
        raise ToolError("Say which equations to format: give anchor (the normal text next to one equation) or all_equations=true, not both.")
    if where not in ("after", "before"):
        raise ToolError("position must be after or before.")
    font = " ".join(str(args.get("font") or "").split())
    half = ""
    if args.get("size_pt") is not None:
        try:
            size = float(args["size_pt"])
        except (TypeError, ValueError):
            raise ToolError("size_pt must be a number of points, such as 10.5 or 12.")
        if not 1 <= size <= 1638 or abs(size * 2 - round(size * 2)) > 1e-9:
            raise ToolError("size_pt must be between 1 and 1638 points, in steps of 0.5.")
        half = str(round(size * 2))
    if not font and not half:
        raise ToolError("Give font, size_pt, or both.")
    notes = []
    if font:
        known = word_fonts()
        if font.lower() not in known:
            close = difflib.get_close_matches(font.lower(), list(known), n=3, cutoff=0.6)
            hint = (" Did you mean: " + ", ".join(known[c] for c in close) + "?") if close else ""
            raise ToolError(f"Word on the user's Mac has no font called {font!r}, so nothing was changed.{hint} "
                            "Equations normally use a math font such as Cambria Math.")
        font = known[font.lower()]
        if not is_math_font(font):
            notes.append(f"NOTE: {font} is not a math font. Word keeps drawing italic letters, Greek letters, operators and the structure "
                         "of an equation (fraction bars, brackets, big operators) with a math font, so mainly upright text such as "
                         "function names and words typed as normal text take this font, and the equation may look mixed. "
                         "For a uniform look, use a math font such as Cambria Math or STIX Two Math (a Times-like design).")
    rest = run_word("formatequation", spec, "all" if every else "one", anchor, occurrence, where, only_font, font, half,
                    cfg.get("author", "Claude"), "1" if dry_run else "0", timeout=280)
    doc_font, n_math, nr0, nr1, same, first_rev, ctx_a, ctx_b, body = rest.split(US, 8)
    rows = []
    for row in body.split(RS) if body else []:
        idx, f_now, h_now, n_spans, status, eq_text = (row.split(GS, 5) + [""] * 6)[:6]
        rows.append({"index": int(idx), "font": f_now, "size": (int(h_now) / 2 if h_now.isdigit() else None),
                     "parts": int(n_spans or 0), "status": status, "text": eq_text})
    changed = [r for r in rows if r["status"] in ("changed", "check_failed")]
    failed = [r for r in rows if r["status"] == "check_failed"]
    untracked = bool(changed) and int(nr1) == int(nr0) and not first_rev
    verified = same == "1" and not failed and not untracked
    want = ", ".join(x for x in (f"font {font}" if font else "", f"size {float(half) / 2:g} pt" if half else "") if x)
    if not dry_run:
        audit({"tool": "format_equation", "document": name, "location": spec.partition(GS)[2],
               "scope": "all" if every else {"anchor": anchor, "where": where, "occurrence": occurrence},
               "only_font": only_font or None, "font": font or None, "size_pt": float(half) / 2 if half else None,
               "changed": [[r["index"], r["font"], flat_equation(r["text"])[:80]] for r in changed], "verified": verified})

    def describe(r):
        size = f"{r['size']:g} pt" if r["size"] else "size unknown"
        font_now = r["font"] or "font unknown"
        part = f", {r['parts']} part(s) in {only_font}" if only_font and r["parts"] and " + " in r["font"] else ""
        label = f"#{r['index']} " if r["index"] else ""
        shown_eq = flat_equation(r["text"]) if r["text"] else "(deleted equation)"
        if len(shown_eq) > 72:
            shown_eq = shown_eq[:70] + "…⟧"
        return f"{label}{shown_eq}  [{font_now}, {size}{part}] → {EQ_STATUS.get(r['status'], r['status'])}"

    lines = []
    scope = f"all {n_math} equations" if every else "the equation " + ("after" if where == "after" else "before") + " the anchor text"
    filt = f", only the parts in {only_font}" if only_font else ""
    if dry_run:
        n_would = sum(r["status"] == "would_change" for r in rows)
        lines.append(f"Dry run, nothing was changed. Setting {want} on {scope}{filt} would change {n_would} equation(s).")
    elif changed:
        lines.append(f"Set {want} on {len(changed)} equation(s), as tracked formatting changes ({scope}{filt}). The text was not changed.")
    else:
        lines.append(f"Nothing was changed: no equation needed it ({scope}{filt}).")
    lines.append(f"The document's default equation font (Equation Options) is {doc_font or 'not set'}; it is not changed by this tool.")
    lines.extend(notes)
    shown = rows if not every else [r for r in rows if r["status"] in ("changed", "check_failed", "would_change")]
    counts = {}
    for r in rows:
        counts[r["status"]] = counts.get(r["status"], 0) + 1
    if every:
        lines.append("Equations by outcome: " + ", ".join(f"{EQ_STATUS.get(k, k)}: {v}" for k, v in counts.items()) + ".")
        fonts, mixed = {}, {}
        for r in rows:
            if r["status"] != "deleted" and r["font"]:
                names = r["font"].split(" + ")
                for f in names:
                    fonts[f] = fonts.get(f, 0) + 1
                    if len(names) > 1:
                        mixed[f] = mixed.get(f, 0) + 1
        lines.append("Fonts in the equations before this call (number of equations using each): "
                     + ", ".join(f"{k}: {v}" + (f" ({mixed[k]} of them together with another font)" if k in mixed else "")
                                 for k, v in sorted(fonts.items(), key=lambda kv: -kv[1])) + ".")
    for r in shown[:80]:
        lines.append("- " + describe(r))
    if len(shown) > 80:
        lines.append(f"- … and {len(shown) - 80} more.")
    if not dry_run and changed:
        if untracked:
            lines.append("WARNING: Word applied the formatting but did not record it as a tracked change, which means the option "
                         "'Track formatting' is off in the user's Word (Review > Track Changes options). The change is NOT tracked. "
                         "Stop formatting and tell the user.")
        else:
            lines.append(f"Word shows these as formatting changes. The document has {nr1} pending revisions.")
    if failed:
        lines.append("WARNING: Word does not report the requested font or size on the equation(s) marked CHECK FAILED; part of it may have been applied. "
                     "Stop editing this document and tell the user.")
    if same != "1":
        lines.append("WARNING: the document's text read back differently from before, although only formatting should have changed. "
                     "Stop editing this document and tell the user.")
    if not every and rows:
        lines.append(f"The equation sits here: …{visible(ctx_a)}«{flat_equation(rows[0]['text'])}»{visible(ctx_b)}…")
    if not dry_run and changed and verified:
        lines.append("Verified by reading the font and size back from Word. The read-back cannot show how the equation looks: "
                     "tell the user which equations you changed.")
    return "\n".join(lines)


DOC_PROP = {"type": "string", "description": "Document file name, for example report.docx. Use word_list_documents to see which documents are available."}
OCC_PROP = {"type": "integer", "description": "When the anchor text occurs more than once, which occurrence to use (counting from 1). Omit or 0 to require it to be unique.", "default": 0}

TOOLS = [
    {"name": "word_list_documents",
     "description": "List the Word documents that may be edited, and whether each is open in the user's Word right now.",
     "inputSchema": {"type": "object", "properties": {}},
     "handler": tool_list_documents},
    {"name": "word_read_document",
     "description": "Read the CURRENT content of a document open in the user's Word (including edits the user has not saved), as numbered paragraphs. Read before you edit.",
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "start_paragraph": {"type": "integer", "description": "First paragraph to return; default 1.", "default": 1},
         "max_paragraphs": {"type": "integer", "description": "Maximum number of paragraphs to return; default 40, at most 200.", "default": 40}},
         "required": ["document"]},
     "handler": tool_read_document},
    {"name": "word_find_text",
     "description": "Find a piece of text in the current content of an open document and return the paragraph and context of each occurrence. Use it to check that an anchor is unique and matches character for character.",
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "query": {"type": "string", "description": "Text to find (case-sensitive, matched character for character)."},
         "context_chars": {"type": "integer", "description": "Characters of context to show on each side; default 60.", "default": 60},
         "max_results": {"type": "integer", "description": "Maximum number of occurrences to show; default 20.", "default": 20}},
         "required": ["document", "query"]},
     "handler": tool_find_text},
    {"name": "word_replace_text",
     "description": ("Replace a piece of text with another as a tracked change; it shows up at once in the Word window the user has open. "
                     "An empty replace deletes the text. find must match the document character for character and be unique (or be picked with occurrence). "
                     "Only the part that actually differs between find and replace is marked as a revision. "
                     "A citation or other field inside find is left untouched as long as replace keeps its visible text; the result shows the passage as read back from Word."),
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "find": {"type": "string", "description": "Existing text in the document, with enough context to be unique."},
         "replace": {"type": "string", "description": "The replacement text. An empty string deletes."},
         "occurrence": OCC_PROP,
         "allow_field_changes": {"type": "boolean", "description": "Set to true only to delete or overwrite a field (a citation, cross-reference or hyperlink) covered by find on purpose. Default false: such an edit is refused.", "default": False}},
         "required": ["document", "find", "replace"]},
     "handler": tool_replace_text},
    {"name": "word_insert_text",
     "description": ("Insert new text after (or before) an anchor text, as a tracked change. Use a line break in text to start a new paragraph. "
                     "Next to a citation or other field the text goes outside the field; the result shows the passage as read back from Word."),
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "anchor": {"type": "string", "description": "Existing text in the document used as the anchor (matching character for character, and unique)."},
         "text": {"type": "string", "description": "The text to insert."},
         "position": {"type": "string", "enum": ["after", "before"], "description": "Insert after or before the anchor; default after.", "default": "after"},
         "occurrence": OCC_PROP},
         "required": ["document", "anchor", "text"]},
     "handler": tool_insert_text},
    {"name": "word_add_comment",
     "description": "Attach a Word comment to a piece of text without changing the text. Good for questions and for explaining an edit.",
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "anchor": {"type": "string", "description": "The existing text to attach the comment to (matching character for character, and unique)."},
         "comment": {"type": "string", "description": "The comment text."},
         "occurrence": OCC_PROP},
         "required": ["document", "anchor", "comment"]},
     "handler": tool_add_comment},
    {"name": "word_format_text",
     "description": ("Change the formatting of a piece of text as a tracked formatting change, without changing the text: bold, italic, underline, "
                     "font colour, highlight, superscript or subscript, each switched on or off. "
                     "find locates the passage (character for character, and unique, or picked with occurrence); target is the part of find to format, "
                     "so a word that occurs many times can be picked out with some context around it. Without target the whole of find is formatted. "
                     "Equations are refused, and so are citations and other fields unless allow_field_changes is set, because Word or Zotero "
                     "regenerates their text and would drop the formatting."),
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "find": {"type": "string", "description": "Existing text in the document, with enough context to be unique."},
         "target": {"type": "string", "description": "The part of find to format; it must occur only once inside find. Default: all of find."},
         "occurrence": OCC_PROP,
         "bold": {"type": "boolean", "description": "true makes the text bold, false removes bold."},
         "italic": {"type": "boolean", "description": "true makes the text italic, false removes italic."},
         "underline": {"type": "boolean", "description": "true adds a single underline, false removes underlining."},
         "superscript": {"type": "boolean", "description": "true raises the text as superscript, false makes it normal again."},
         "subscript": {"type": "boolean", "description": "true lowers the text as subscript, false makes it normal again."},
         "color": {"type": "string", "description": "Font colour as hex RGB, for example \"#C00000\" (dark red) or \"#0070C0\" (blue); \"auto\" restores the automatic colour."},
         "highlight": {"type": "string", "description": "Highlight colour: yellow, bright green, turquoise, pink, blue, red, dark blue, teal, green, violet, "
                                                       "dark red, dark yellow, gray50, gray25 or black; \"none\" removes the highlight."},
         "allow_field_changes": {"type": "boolean", "description": "Set to true only to format a citation or other field on purpose. Default false.", "default": False}},
         "required": ["document", "find"]},
     "handler": tool_format_text},
    {"name": "word_list_images",
     "description": "List the inline pictures in the document: index, displayed size, and the text above and below each (the text below is usually the caption). Use it before replacing a picture to confirm which one.",
     "inputSchema": {"type": "object", "properties": {"document": DOC_PROP}, "required": ["document"]},
     "handler": tool_list_images},
    {"name": "word_insert_image",
     "description": ("Insert a NEW picture next to an anchor text, as a tracked change. For a figure, use the start of its caption as the anchor with position before: "
                     "the picture then gets a paragraph of its own above the caption. "
                     "image_path is a file path ON THE MACHINE YOU ARE RUNNING ON; the local client reads the file and sends it. "
                     "The default is a 900 dpi PNG: a PDF is rendered to a 900 dpi PNG, and a PNG below that resolution is swapped for a PDF of the same name next to it, "
                     "if there is one. Without width_cm the picture keeps its natural size, scaled down if needed to fit the width of the text area. "
                     "To swap a picture that is already there, use word_replace_image instead."),
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "image_path": {"type": "string", "description": "Path of the image on your machine, PNG or PDF."},
         "anchor": {"type": "string", "description": "A piece of existing text next to where the picture should go (matching character for character, and unique), usually the start of the figure's caption."},
         "position": {"type": "string", "enum": ["before", "after"], "description": "Put the picture before or after the anchor; default before (figure above its caption).", "default": "before"},
         "occurrence": OCC_PROP,
         "width_cm": {"type": "number", "description": "Displayed width in centimetres; the height follows the image's proportions. Omit to keep the natural size, limited to the width of the text area."},
         "own_paragraph": {"type": "boolean", "description": "Give the picture a paragraph of its own (default true). Set false to place it inline within the text.", "default": True},
         "dpi": {"type": "integer", "description": "Target resolution; default 900.", "default": 900}},
         "required": ["document", "image_path", "anchor"]},
     "handler": tool_insert_image},
    {"name": "word_insert_equation",
     "description": ("Insert a real Word equation (an equation object, not a picture and not plain characters) next to an anchor text, as a tracked change. "
                     "Write the formula in LaTeX, as one formula without $ signs. Supported: fractions, roots, sub- and superscripts, sums, products and integrals with limits, "
                     "Greek letters and the usual symbols, accents, \\text, \\mathrm, \\mathbf, \\mathbb, \\mathcal, functions such as \\log and \\operatorname, "
                     "\\left and \\right, matrices, cases and aligned. Anything else is refused with a message instead of being guessed. "
                     "By default the equation sits inline in the sentence; own_paragraph=true makes it a centred display equation in a paragraph of its own. "
                     "Write the surrounding sentence first with word_insert_text, then put each equation after or before normal text; "
                     "an equation cannot go directly next to another equation. No spaces are added around it, so leave the ones you want in the text. "
                     "Equation numbers are not added. "
                     "For a formula that LaTeX mode refuses, format=\"unicodemath\" takes Word's own linear format, for example (a+b)/(c+d) or ∑_(i=1)^n▒x_i."),
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "equation": {"type": "string", "description": "The formula, in LaTeX by default, for example \\hat{\\beta} = \\frac{\\mathrm{Cov}(x, y)}{\\mathrm{Var}(x)}."},
         "anchor": {"type": "string", "description": "A piece of existing normal text next to where the equation should go (matching character for character, and unique)."},
         "position": {"type": "string", "enum": ["after", "before"], "description": "Put the equation after or before the anchor; default after.", "default": "after"},
         "occurrence": OCC_PROP,
         "own_paragraph": {"type": "boolean", "description": "Give the equation a paragraph of its own, as a display equation (default false: inline).", "default": False},
         "format": {"type": "string", "enum": ["latex", "unicodemath"], "description": "How equation is written; default latex.", "default": "latex"}},
         "required": ["document", "equation", "anchor"]},
     "handler": tool_insert_equation},
    {"name": "word_delete_equation",
     "description": ("Delete the equation that directly follows (or precedes) an anchor text, as a tracked change. Use it to remove a wrong equation before inserting a corrected one "
                     "with word_insert_equation. The anchor is normal text next to the equation; for an equation in a paragraph of its own, "
                     "use the end of the paragraph above it with position after, or the start of the paragraph below it with position before."),
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "anchor": {"type": "string", "description": "Normal text right next to the equation (matching character for character, and unique)."},
         "position": {"type": "string", "enum": ["after", "before"], "description": "Whether the equation comes after or before the anchor; default after.", "default": "after"},
         "occurrence": OCC_PROP},
         "required": ["document", "anchor"]},
     "handler": tool_delete_equation},
    {"name": "word_format_equation",
     "description": ("Change the font and/or the font size of equations as tracked formatting changes, without changing what they say: "
                     "one equation (the one right after or before an anchor text, found as for word_delete_equation) or every equation in the document "
                     "with all_equations=true. only_font limits the change to the parts that are now in that font, for example to switch equations "
                     "typed in DejaVu Math TeX Gyre over to Cambria Math and leave everything else alone. "
                     "Run it first with dry_run=true to see which fonts the equations use and what would change. "
                     "Use a math font (Cambria Math, STIX Two Math, ...): with a text font such as Times New Roman, Word still draws letters, "
                     "operators and structures with a math font. The document's default equation font (Equation Options) is reported, not changed."),
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "font": {"type": "string", "description": "New font name, for example \"Cambria Math\" or \"STIX Two Math\"; it must be installed in the user's Word."},
         "size_pt": {"type": "number", "description": "New font size in points, in steps of 0.5, for example 10.5 or 12."},
         "all_equations": {"type": "boolean", "description": "true formats every equation in the document. Use either this or anchor.", "default": False},
         "anchor": {"type": "string", "description": "Normal text right next to the one equation to format (matching character for character, and unique). Use either this or all_equations."},
         "position": {"type": "string", "enum": ["after", "before"], "description": "Whether the equation comes after or before the anchor; default after.", "default": "after"},
         "occurrence": OCC_PROP,
         "only_font": {"type": "string", "description": "Only change the parts of the equations that are now in this font; parts in other fonts stay as they are."},
         "dry_run": {"type": "boolean", "description": "true only reports which equations would change and the fonts they have now; nothing is changed.", "default": False}},
         "required": ["document"]},
     "handler": tool_format_equation},
    {"name": "word_replace_image",
     "description": ("Replace one picture in the document with a new image as a tracked change: the new picture keeps the old one's displayed width, and its height follows the new image's proportions. "
                     "image_path is a file path ON THE MACHINE YOU ARE RUNNING ON; the local client reads the file and sends it. "
                     "The default is a 900 dpi PNG: a PDF is rendered to a 900 dpi PNG, and a PNG below that resolution is swapped for a PDF of the same name next to it, "
                     "if there is one. Say which picture with near_text (usually the start of its caption) or image_index."),
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "image_path": {"type": "string", "description": "Path of the new image on your machine, PNG or PDF."},
         "near_text": {"type": "string", "description": "A piece of existing text next to the picture (matching character for character, and unique), usually the start of its caption."},
         "side": {"type": "string", "enum": ["above", "below"], "description": "Whether the picture is above or below near_text; default above (figure above its caption).", "default": "above"},
         "image_index": {"type": "integer", "description": "The picture index given by word_list_images. Use either this or near_text."},
         "occurrence": OCC_PROP,
         "dpi": {"type": "integer", "description": "Target resolution; default 900.", "default": 900}},
         "required": ["document", "image_path"]},
     "handler": tool_replace_image},
    {"name": "word_list_changes",
     "description": "List the pending revisions in the document (who, inserted or deleted, the text) and the comments, to see which changes still await the user's review.",
     "inputSchema": {"type": "object", "properties": {
         "document": DOC_PROP,
         "max_items": {"type": "integer", "description": "Maximum number of items to list; default 100.", "default": 100}},
         "required": ["document"]},
     "handler": tool_list_changes},
]
TOOL_INDEX = {t["name"]: t for t in TOOLS}


# ---------------------------------------------------------------- MCP protocol

def handle_request(msg):
    method = msg.get("method")
    params = msg.get("params") or {}
    if method == "initialize":
        requested = params.get("protocolVersion")
        version = requested if requested in KNOWN_PROTOCOLS else KNOWN_PROTOCOLS[0]
        return {"protocolVersion": version, "capabilities": {"tools": {}},
                "serverInfo": SERVER_INFO, "instructions": INSTRUCTIONS}
    if method == "ping":
        return {}
    if method == "tools/list":
        return {"tools": [{k: v for k, v in t.items() if k != "handler"} for t in TOOLS]}
    if method == "tools/call":
        tool = TOOL_INDEX.get(params.get("name"))
        if tool is None:
            raise LookupError("unknown tool")
        args = params.get("arguments") or {}
        try:
            for key in tool["inputSchema"].get("required", []):
                if key not in args:
                    raise ToolError(f"Required argument {key} is missing.")
            text = tool["handler"](args)
            return {"content": [{"type": "text", "text": text}], "isError": False}
        except ToolError as exc:
            return {"content": [{"type": "text", "text": str(exc)}], "isError": True}
        except Exception as exc:  # do not let one failed call take the connection down
            log(f"tool {params.get('name')} crashed: {exc!r}")
            return {"content": [{"type": "text", "text": f"Internal error in the bridge server: {exc}"}], "isError": True}
    raise LookupError("method not found")


def serve_connection(conn, token):
    conn.settimeout(15)
    reader = conn.makefile("r", encoding="utf-8", newline="\n")
    writer = conn.makefile("w", encoding="utf-8", newline="\n")
    try:
        first = reader.readline().rstrip("\n")
        if not first.startswith("AUTH ") or not hmac.compare_digest(first[5:].encode(), token.encode()):
            log("rejected a connection: bad or missing token")
            return
        conn.settimeout(None)
        for line in reader:
            line = line.strip()
            if not line:
                continue
            try:
                msg = json.loads(line)
            except ValueError:
                continue
            if not isinstance(msg, dict) or "method" not in msg:
                continue
            if "id" not in msg:
                continue  # a notification; no reply needed
            try:
                reply = {"jsonrpc": "2.0", "id": msg["id"], "result": handle_request(msg)}
            except LookupError as exc:
                reply = {"jsonrpc": "2.0", "id": msg["id"], "error": {"code": -32601, "message": str(exc)}}
            writer.write(json.dumps(reply, ensure_ascii=False) + "\n")
            writer.flush()
    except (OSError, ValueError):
        pass
    finally:
        try:
            conn.close()
        except OSError:
            pass


# ---------------------------------------------------------------- SSH tunnel upkeep

def ssh_base(control_path):
    # Only ride the existing master connection; fail locally at once when it is gone, and never authenticate to the remote host.
    return ["/usr/bin/ssh", "-F", "/dev/null", "-S", control_path,
            "-o", "ControlMaster=no", "-o", "BatchMode=yes",
            "-o", "ProxyCommand=/bin/sh -c 'exit 1'", "word-bridge-tunnel"]


def control_path_for(host):
    out = subprocess.run(["/usr/bin/ssh", "-G", host], capture_output=True, text=True, timeout=15).stdout
    for line in out.splitlines():
        if line.lower().startswith("controlpath "):
            return os.path.expanduser(line.split(" ", 1)[1].strip())
    return None


def tunnel_keeper():
    state = None
    while True:
        try:
            cfg = load_config()
            host = cfg.get("ssh_host")
            remote_sock = cfg.get("remote_socket")
            local_sock = os.path.expanduser(cfg.get("local_socket", os.path.join(BASE, "bridge.sock")))
            if host and remote_sock:
                cp = control_path_for(host)
                if not cp or not os.path.exists(cp):
                    new_state = "no-master"
                else:
                    base = ssh_base(cp)
                    probe = subprocess.run(base + ["python3", "~/.word-bridge/client.py", "--ping"],
                                           capture_output=True, text=True, timeout=40)
                    if probe.returncode == 0:
                        new_state = "up"
                    else:
                        subprocess.run(base + ["rm", "-f", remote_sock], capture_output=True, timeout=30)
                        subprocess.run(base[:1] + ["-F", "/dev/null", "-S", cp, "-O", "cancel",
                                                   "-R", f"{remote_sock}:{local_sock}", "word-bridge-tunnel"],
                                       capture_output=True, timeout=30)
                        fwd = subprocess.run(base[:1] + ["-F", "/dev/null", "-S", cp, "-O", "forward",
                                                         "-R", f"{remote_sock}:{local_sock}", "word-bridge-tunnel"],
                                             capture_output=True, text=True, timeout=30)
                        new_state = "forwarded" if fwd.returncode == 0 else "forward-failed: " + fwd.stderr.strip()[:200]
                if new_state != state:
                    log(f"tunnel to {host}: {new_state}")
                    state = new_state
        except Exception as exc:
            if str(exc) != state:
                log(f"tunnel keeper error: {exc!r}")
                state = str(exc)
        time.sleep(30)


# ---------------------------------------------------------------- Entry point

def print_open_documents():
    """For the user: the open documents and the location string that pins each one in allowed_documents."""
    opened = open_documents()
    if not opened:
        print("No document is open in Word.")
        return
    print("Documents open in Word. To pin an allow-list entry to one file, put its location in allowed_documents instead of the bare name.")
    for name, places in opened.items():
        note = "   (open more than once: the bridge refuses this name until one copy is closed)" if len(places) > 1 else ""
        print(f"\n  {name}{note}")
        for place in places:
            print("      " + ("(Word has lost track of this document; close it and open it again)" if place is None else place or "(not saved yet)"))


def main():
    if "--list-open" in sys.argv:
        try:
            print_open_documents()
        except ToolError as exc:
            sys.exit(str(exc))
        return
    os.umask(0o077)
    cfg = load_config()
    token = load_token()
    sock_path = os.path.expanduser(cfg.get("local_socket", os.path.join(BASE, "bridge.sock")))
    if os.path.exists(sock_path):
        os.unlink(sock_path)
    server = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
    server.bind(sock_path)
    os.chmod(sock_path, 0o600)
    server.listen(8)
    log(f"word-bridge listening on {sock_path}; allowed documents: {[entry_name(e) for e in cfg.get('allowed_documents', [])]}")
    if "--no-tunnel" not in sys.argv:
        threading.Thread(target=tunnel_keeper, daemon=True).start()
    while True:
        conn, _ = server.accept()
        threading.Thread(target=serve_connection, args=(conn, token), daemon=True).start()


if __name__ == "__main__":
    main()
