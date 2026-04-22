import csv
import re
from pathlib import Path


DEFAULT_RULES = {
    "更换": "Replace",
    "维修": "Repair",
    "检修": "Overhaul",
    "检查": "Inspect",
    "巡查": "Patrol",
    "维护": "Maintenance",
    "保养": "Maintenance",
    "清理": "Clean",
    "清洁": "Clean",
    "水处理": "Water treatment",
    "污水": "Sewage",
    "照明": "Lighting",
    "中央空调": "Central Air Conditioning",
    "空调": "Air Conditioning",
    "系统": "System",
    "并": "and",
    "反洗": "Reverse flush",
    "加氯": "Add chlorine",
    "化粪池": "Septic tank",
    "更换化粪池": "Replace septic tank",
    "更换灯泡": "Replace light bulb",
}


def normalize_cn(text):
    s = "" if text is None else str(text)
    s = s.replace("\n", " ").strip()
    s = re.sub(r"\s+", " ", s)
    return s


class JobSummaryTranslator:
    def __init__(self, memory_path, rules=None):
        self.memory_path = Path(memory_path)
        self.rules = dict(DEFAULT_RULES)
        if rules:
            self.rules.update(rules)
        self._load_lexicon_from_csv()

    def _load_lexicon_from_csv(self):
        if not self.memory_path.exists():
            self.memory_path.parent.mkdir(parents=True, exist_ok=True)
            with self.memory_path.open("w", encoding="utf-8-sig", newline="") as f:
                w = csv.DictWriter(
                    f,
                    fieldnames=[
                        "cn_text",
                        "en_text",
                        "cn_text_2",
                        "en_text_2",
                        "cn_text_3",
                        "en_text_3",
                        "cn_text_4",
                        "en_text_4",
                    ],
                )
                w.writeheader()
            return
        with self.memory_path.open("r", encoding="utf-8-sig", newline="") as f:
            r = csv.DictReader(f)
            for row in r:
                # 兼容多列词库：
                # A/B: cn_text/en_text
                # D/E: cn_text_2/en_text_2
                # G/H: cn_text_3/en_text_3
                # J/K: cn_text_4/en_text_4
                for cn_key, en_key in [
                    ("cn_text", "en_text"),
                    ("cn_text_2", "en_text_2"),
                    ("cn_text_3", "en_text_3"),
                    ("cn_text_4", "en_text_4"),
                ]:
                    cn = normalize_cn(row.get(cn_key, ""))
                    en = normalize_cn(row.get(en_key, ""))
                    if cn and en:
                        self.rules[cn] = en

    def _rule_translate(self, text):
        s = normalize_cn(text)
        if not s:
            return ""
        keys = sorted(self.rules.keys(), key=len, reverse=True)
        i = 0
        pieces = []
        raw_buf = []

        def flush_raw():
            if raw_buf:
                pieces.append("".join(raw_buf))
                raw_buf.clear()

        while i < len(s):
            ch = s[i]
            if ch.isspace():
                flush_raw()
                i += 1
                continue

            hit = None
            for k in keys:
                if s.startswith(k, i):
                    hit = k
                    break

            if hit:
                flush_raw()
                pieces.append(self.rules[hit])
                i += len(hit)
                continue

            # 标点作为分隔，不直接进入结果
            if ch in ",，;；/|、":
                flush_raw()
                i += 1
                continue

            raw_buf.append(ch)
            i += 1

        flush_raw()

        out = " ".join(p.strip() for p in pieces if str(p).strip())
        out = re.sub(r"\s+", " ", out).strip()
        return out if out else s

    def translate(self, cn_text):
        s = normalize_cn(cn_text)
        if not s:
            return ""
        out = self._rule_translate(s)
        if out:
            return out
        return s

    def flush(self):
        # 词典模式不自动写回，CSV 由人工维护
        return
