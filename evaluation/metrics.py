import re
from difflib import SequenceMatcher

def extract_requirement_ids(specification):
    return sorted(set(re.findall(r"\b(?:REQ|US|FR)-\d+\b", specification, flags=re.I)), key=lambda x: (re.sub(r"\D", "", x), x))

def requirement_coverage(requirement_ids, cases):
    covered = {c.requirement_id.upper() for c in cases if c.requirement_id != "UNSPECIFIED"}
    ids = [x.upper() for x in requirement_ids]
    missing = [r for r in ids if r not in covered]
    total = len(ids)
    return {"total": total, "coverage": (total-len(missing))/total if total else 0, "uncovered": missing}

def duplicate_candidates(cases, threshold=0.82):
    out = []
    for i in range(len(cases)):
        for j in range(i+1, len(cases)):
            a = " ".join([cases[i].title, cases[i].preconditions, *cases[i].steps, cases[i].expected_result]).lower()
            b = " ".join([cases[j].title, cases[j].preconditions, *cases[j].steps, cases[j].expected_result]).lower()
            score = SequenceMatcher(None, a, b).ratio()
            if score >= threshold: out.append({"Тест-кейс 1": cases[i].id, "Тест-кейс 2": cases[j].id, "Схожість": round(score, 3)})
    return out
