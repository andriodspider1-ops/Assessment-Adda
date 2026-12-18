def parse_mcqs_from_docx_text(raw_text: str):
    """Parses MCQs with A./B./C./D. options and trailing 1. C / 1.\tC answer keys."""
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in raw_text.splitlines() if ln.strip()]
    questions = []
    answer_key = {}
    current = None
    in_key_section = False

    key_header = re.compile(r"^(?:answer\s*key|answer\s*sheet|solutions?|key)\s*:?$", re.IGNORECASE)
    q_pattern = re.compile(r"^(?:Q(?:uestion)?\s*(\d+)[\).\:\-]?|(\d+)[\).\:])\s*(.+)$", re.IGNORECASE)
    opt_pattern = re.compile(r"^(?:Option\s*)?([A-D])[\).\:\-]\s*(.+)$", re.IGNORECASE)
    inline_ans = re.compile(
        r"^(?:Ans(?:wer)?|Correct(?:\s*Answer)?|Key)\s*[:\-]\s*(?:Option\s*)?(.+)$", re.IGNORECASE
    )
    key_line_pattern = re.compile(
        r"^Q?\s*(\d+)\s*[\).\:\-\t]+\s*(?:Option\s*)?([A-D1-4])\s*$", re.IGNORECASE
    )

    def finalize_current():
        if not current:
            return
        if current.get("question") and len(current["options"]) >= 2:
            opts = current["options"][:4]
            while len(opts) < 4:
                opts.append(f"Option {len(opts) + 1}")
            idx = current.get("correct_index", 0)
            if not isinstance(idx, int) or not (0 <= idx < len(opts)):
                idx = 0
            questions.append(
                {
                    "q_num": current.get("q_num"),
                    "question": current["question"],
                    "options": opts,
                    "correct_index": idx,
                }
            )

    for line in lines:
        if key_header.match(line):
            finalize_current()
            current = None
            in_key_section = True
            continue

        # Detect trailing answer-key lines like "1. C" or "50. B" even without a header
        key_match = key_line_pattern.match(line)
        if key_match and (in_key_section or (current is not None and len(current["options"]) == 4 and int(key_match.group(1)) == 1)):
            finalize_current()
            current = None
            in_key_section = True

        if in_key_section:
            parts = [p.strip() for p in line.split("|") if p.strip()]
            if len(parts) >= 2 and len(parts) % 2 == 0 and all(
                re.fullmatch(r"Q?\s*\d+", parts[i], re.I) for i in range(0, len(parts), 2)
            ):
                for i in range(0, len(parts), 2):
                    q_num = int(re.sub(r"\D", "", parts[i]))
                    answer_key[q_num] = parts[i + 1].upper()
                continue

            compact_pairs = re.findall(
                r"Q?\s*(\d+)\s*[\).\:\-\s]+\s*(?:Option\s*)?([A-D1-4])(?=\s|$|,|;)",
                line,
                flags=re.IGNORECASE,
            )
            if compact_pairs:
                for q_num_str, ans_token in compact_pairs:
                    answer_key[int(q_num_str)] = ans_token.upper()
                continue

            m = key_line_pattern.match(line)
            if m:
                answer_key[int(m.group(1))] = m.group(2).upper()
            continue

        ans_match = inline_ans.match(line)
        if ans_match and current:
            val = ans_match.group(1).strip()
            idx = _token_to_index(val, len(current["options"]) or 4)
            if idx is not None:
                current["correct_index"] = idx
            continue

        opt_match = opt_pattern.match(line)
        if opt_match and current:
            current["options"].append(opt_match.group(2).strip())
            continue

        q_match = q_pattern.match(line)
        if q_match:
            finalize_current()
            q_num = int(q_match.group(1) or q_match.group(2))
            current = {
                "q_num": q_num,
                "question": q_match.group(3).strip(),
                "options": [],
                "correct_index": 0,
            }
        elif current and not current["options"]:
            current["question"] = f"{current['question']} {line}".strip()

    finalize_current()

    for i, q in enumerate(questions, start=1):
        q_num = q.pop("q_num", None) or i
        ans_val = answer_key.get(q_num)
        if ans_val is not None:
            idx = _token_to_index(ans_val, len(q["options"]))
            if idx is not None:
                q["correct_index"] = idx

    return questions
