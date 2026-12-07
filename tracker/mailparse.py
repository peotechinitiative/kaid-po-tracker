"""Rule-based reading of PO approval / decline emails. No Django, no AI: pure Python."""
import re

PO_RE = re.compile(r"\bPO-?\s?NG\s?(\d{6,}(?:-\d+)?)\b", re.I)

# Sentences that ASK for a decision or say it is still open are never decisions.
REQUEST_RE = re.compile(
    r"\b(please|kindly|pls|requesting|request(ed)? (for )?approval|for (your )?approval|"
    r"pending|awaiting|await|yet to be|not yet|needs? approval|seeking approval|"
    r"can you approve|could you approve|will be approved|to be approved|if approved)\b", re.I)
DECLINE_RE = re.compile(
    r"\b(declin(e|ed|es)|reject(ed|s)?|disapprov(e|ed)|denied|not approved|isn'?t approved|"
    r"is not approved|cannot approve|can'?t approve|unable to approve|not (been )?approved|"
    r"won'?t approve|do not approve|don'?t approve)\b", re.I)
APPROVE_RE = re.compile(r"\b(approved|approve|approval (is )?granted|has been approved|go ahead)\b", re.I)

_QUOTE_START = re.compile(
    r"^\s*(-{2,}\s*original message\s*-{2,}|_{5,}|from:\s.+|on .{5,120} wrote:|"
    r"sent from my|>+.*)$", re.I)


def norm_po(raw: str) -> str:
    m = PO_RE.search(raw)
    return f"PO-NG{m.group(1)}" if m else raw.strip().upper()


def strip_quoted(text: str) -> str:
    """Keep only the newest reply: cut at the first quoted-thread marker."""
    out = []
    for line in text.replace("\r", "").split("\n"):
        if out and _QUOTE_START.match(line):
            break
        if _QUOTE_START.match(line) and not out and line.lstrip().startswith(">"):
            continue
        out.append(line)
    return "\n".join(out).strip()


def sentence_decision(s: str):
    if REQUEST_RE.search(s):
        return None
    if DECLINE_RE.search(s):
        return "declined"
    if APPROVE_RE.search(s):
        return "approved"
    return None


def analyse(subject: str, body: str):
    """Return [{po, decision, evidence, confidence}] for every PO number mentioned.

    confidence 'high' = the decision word and the PO number are in the same sentence.
    'low' = decision came from a sentence without a PO number (e.g. 'Approved.' under a list).
    decision 'unclear' = no decision found or the email contradicts itself.
    """
    text = strip_quoted(body)
    sents = [x.strip() for x in re.split(r"(?<=[.!?])\s+|\n+", text) if x.strip()]
    sub_pos = [norm_po(m.group(0)) for m in PO_RE.finditer(subject or "")]
    found, generic, order = {}, [], []

    def note(po):
        if po not in order:
            order.append(po)

    for po in sub_pos:
        note(po)
    for s in sents:
        pos = [norm_po(m.group(0)) for m in PO_RE.finditer(s)]
        for po in pos:
            note(po)
        d = sentence_decision(s)
        if not d:
            continue
        if pos:
            for po in pos:
                found.setdefault(po, []).append((d, s, "high"))
        else:
            generic.append((d, s))
    gdec = {d for d, _ in generic}
    res = []
    for po in order:
        hits = found.get(po)
        if hits:
            decs = {h[0] for h in hits}
            if len(decs) == 1:
                res.append(dict(po=po, decision=hits[0][0], evidence=hits[0][1][:300], confidence="high"))
            else:
                res.append(dict(po=po, decision="unclear", evidence=hits[-1][1][:300], confidence="low"))
        elif len(gdec) == 1:
            res.append(dict(po=po, decision=generic[0][0], evidence=generic[0][1][:300], confidence="low"))
        else:
            res.append(dict(po=po, decision="unclear", evidence="", confidence="low"))
    return res
