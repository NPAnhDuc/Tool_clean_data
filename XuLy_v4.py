import json
import os
import re
from difflib import SequenceMatcher
import requests
import urllib3
import pandas as pd
from pathlib import Path

# Tat canh bao SSL
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ---------------- CONFIG ----------------
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
MODEL_NAME = "gemini-2.5-flash"

BASE = Path(r"C:\MyAnhDuc\Duplicate\Check_duplicate_v3\NPAnhDuc-Done_tool_QCD\Testcase\Data")
FILE_INPUT = BASE / "Vivi Command List_VN_fn_.xlsx"
DIR_CLEAN = BASE / "Data_Cleaned"

PROMPT_TEMPLATE = """\
You are a QA consistency checker for EV in-vehicle software test cases.

Your job: check if the 4 test fields (Test Purpose, Pre-Action, Action, Expected result) are logically consistent with each other.

--- HOW TO USE DESCRIPTION ---
Description is a background story (JIRA parent story). It lists general Vivi capabilities and safety rules.
It does NOT enumerate every sub-feature. Do NOT use it to disqualify a test case.
Use it only to understand the domain (e.g. Vivi voice assistant, climate, media, navigation).

--- JUDGING RULES ---
1. PRIMARY check: Are Test Purpose, Pre-Action, Action, and Expected result logically consistent with each other?
   - Same feature/object being tested?
   - Pre-Action conditions match what the Purpose sets up?
   - Action matches what Purpose says to do?
   - Expected result is the correct outcome for that Action under those Pre-Action conditions?

2. MATCH if all 4 fields point to the same feature, condition, and scenario.
   - Minor wording differences are fine.
   - Missing fields: judge from remaining fields only.

3. MISMATCH only when there is a clear logical contradiction BETWEEN the 4 fields, for example:
   - Purpose says "when volume is MAX" but Pre-Action sets "volume is NOT max"
   - Purpose says "Báº­t rear AC" but Expected result says "front AC turned on"
   - Purpose says "Decrease fan speed" but Action command is "TÄƒng quáº¡t giÃ³" (increase)
   - Purpose says "sound is not playing" but Expected result says "sound is still playing"
   - Pre-Action states a condition that is the opposite of what Purpose/Steps require

4. Do NOT mark MISMATCH just because:
   - Description does not explicitly mention the sub-feature being tested
   - The test is a boundary/edge case (e.g. volume at max, volume at min, AC already on)
   - The Expected result handles a no-op gracefully (e.g. "volume stays at max")

Row:
Description (background context only): {description_short}
Test Purpose: {purpose}
Pre-Action: {pre_action}
Action: {action}
Expected result: {expected}

Reply with exactly 2 lines:
Status: MATCH or MISMATCH
Reason: one short sentence explaining the key consistency or contradiction between Purpose/Pre-Action/Action/Expected"""

FEATURE_PATTERNS = {
    "usb": [
        r"\busb\b",
        r"\bntfs\b",
        r"\bfat\b",
        r"\bmedia\b",
        r"\bmusic\b",
        r"\bvideo\b",
        r"\bsong\b",
    ],
    "carplay": [
        r"\bcar\s*play\b",
        r"\bcarplay\b",
        r"\biphone\b",
        r"\bcarplay app\b",
        r"\bios\b",
    ],
    "vin_search": [
        r"\bvin\b",
        r"vehicle selection",
        r"remote diagnostic",
        r"search box",
        r"view detail",
        r"search result",
        r"\bsearching history\b",
    ],
    "brake": [
        r"\bbrake\b",
        r"\bpedal\b",
        r"\bbcm\b",
        r"brake light",
        r"brake sw sts",
    ],
    # TÃ¡ch gear/power state ra group riÃªng, trÃ¡nh false positive vá»›i brake
    "power_state": [
        r"\bgear\s*=\s*p\b",
        r"\bgear\s*=\s*n\b",
        r"\bgear\s+is\s+p\b",
        r"\bgear\s+is\s+n\b",
        r"\bvehicle\s+state\b",
        r"\boperation\s+state\b",
        r"\bon\s+driver\s+present\b",
        r"\bemotor\s+running\b",
    ],
    "vivi": [
        r"\bvivi\b",
        r"\bcommand\b",
        r"\bvoice\b",
        r"\bsay command\b",
        r"\badvanced\b",
    ],
    "sound": [
        r"\bsound\b",
        r"\bmute\b",
        r"\bvolume\b",
        r"\baudio\b",
        r"\bradio\b",
        r"\bunmute\b",
    ],
    "climate": [
        r"\bclimate\b",
        r"\btemperature\b",
        r"\bhvac\b",
        r"\bair conditioner\b",
        r"\bdefrost\b",
        r"\bfan\b",
    ],
    "window": [
        r"\bwindow\b",
        r"\bsunroof\b",
        r"\btrunk\b",
        r"\bdoor\b",
        r"\bseat\b",
    ],
    "charging": [
        r"\bcharge\b",
        r"\bcharging\b",
        r"\bplug\b",
        r"\bbattery\b",
        r"\bevse\b",
        r"\bcharger\b",
    ],
    "navigation": [
        r"\bnavigation\b",
        r"\bmap\b",
        r"\broute\b",
        r"\bdestination\b",
        r"\bpoi\b",
        r"\bguidance\b",
    ],
    "diagnostic": [
        r"\bdiagnostic\b",
        r"\bdtc\b",
        r"\becu\b",
        r"\btrouble code\b",
        r"\bremote diagnostic\b",
        r"\bvehicle information\b",
        r"\bvin code\b",
    ],
    "bluetooth_phone": [
        r"\bbluetooth\b",
        r"\bphone\b",
        r"\bcall\b",
        r"\bcontacts?\b",
        r"\bpair(ing)?\b",
        r"\bconnected\b",
    ],
    "media_app": [
        r"\bmedia\b",
        r"\bplay\b",
        r"\bplayer\b",
        r"\bmusic\b",
        r"\bvideo\b",
        r"\baudio\b",
        r"\bapp\b",
    ],
    "ui_visibility": [
        r"\benabled\b",
        r"\bdimmed\b",
        r"\bvisible\b",
        r"\bopened\b",
        r"\bopened\b",
        r"\bcannot open\b",
    ],
}

STRICT_RULE_MODE = True
CORE_RULE_TAGS = {
    "usb",
    "carplay",
    "vin_search",
    "brake",
    "power_state",
    "vivi",
    "sound",
    "climate",
    "window",
    "charging",
    "navigation",
    "diagnostic",
}

KEYWORD_STOPWORDS = {
    "the", "a", "an", "and", "or", "to", "of", "in", "on", "for", "with",
    "from", "by", "is", "are", "was", "were", "be", "been", "being", "if",
    "when", "then", "that", "this", "these", "those", "shall", "should",
    "can", "could", "will", "may", "must", "not", "no", "yes", "do", "does",
    "did", "into", "out", "up", "down", "over", "under", "before", "after",
    "via", "as", "at", "it", "its", "their", "his", "her", "our", "your",
    "user", "vehicle", "system", "screen", "app", "button", "result",
    "expected", "action", "purpose", "pre", "condition", "test", "verify",
    "allow", "support", "able", "need", "want", "use", "open", "close",
    "select", "observe", "tap", "go", "goes", "press", "release", "input",
    "display", "shown", "show", "turn", "play", "check", "make", "sure",
    "available", "related", "detail", "details", "status", "state", "mode",
    "feature", "list", "command", "commands", "request", "requests", "more",
    "other", "also", "only", "current", "same", "different", "inside",
    "during", "background", "active", "vehicle", "driver", "can", "cannot",
}

FIELD_ALIASES = {
    "description": ["Description"],
    "purpose": ["Test Purpose"],
    "pre_action": ["Pre-Action", "Pre-Condition", "Pre-condition"],
    "action": ["Test Steps.Action", "Test Steps.Action for vivi VN", "Test Steps.Action for vivi", "Action"],
    "expected": ["Test Steps.Expected result", "Expected result", "Expected"],
}


def truncate_description(text, max_chars=300):
    """
    Cáº¯t Description xuá»‘ng cÃ²n tá»‘i Ä‘a max_chars kÃ½ tá»±.
    Description lÃ  JIRA parent story ráº¥t dÃ i (~500-1000 tá»«), chá»©a nhiá»u boilerplate.
    Chá»‰ láº¥y pháº§n Ä‘áº§u Ä‘á»ƒ AI biáº¿t domain context, trÃ¡nh bá»‹ anchor vÃ o nÃ³.
    """
    if not text or text == "N/A":
        return "N/A"
    if len(text) <= max_chars:
        return text
    # Cáº¯t táº¡i cÃ¢u hoÃ n chá»‰nh gáº§n nháº¥t trÆ°á»›c max_chars
    truncated = text[:max_chars]
    last_period = truncated.rfind(".")
    if last_period > max_chars // 2:
        truncated = truncated[: last_period + 1]
    return truncated + " [...]"



def clean_id(val):
    if pd.isna(val):
        return val
    matches = re.findall(r"\[ISSUE:\d+\]", str(val))
    return ",".join(matches) if matches else str(val).strip()


def normalize_text(val):
    if pd.isna(val):
        return "N/A"
    text = str(val).replace("_x000D_", "\n").replace("\r", "\n").strip()
    if not text or text.lower() == "nan":
        return "N/A"
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n\s+", "\n", text)
    return text


def get_field(row, field_key):
    for col in FIELD_ALIASES.get(field_key, [field_key]):
        if col in row.index:
            return normalize_text(row.get(col))
    return "N/A"


def extract_keywords(text):
    text = normalize_text(text).lower()
    # Báº¯t tá»«ng token Ä‘Æ¡n láº» (khÃ´ng giá»›i háº¡n 2 tá»« nhÆ° trÆ°á»›c)
    raw_tokens = re.findall(r"[a-z0-9]+", text)
    keywords = set()
    for token in raw_tokens:
        if len(token) < 3:
            continue
        if token in KEYWORD_STOPWORDS:
            continue
        keywords.add(token)
    # ThÃªm bigram cÃ³ nghÄ©a (2 tá»« liÃªn tiáº¿p khÃ´ng pháº£i stopword)
    for i in range(len(raw_tokens) - 1):
        a, b = raw_tokens[i], raw_tokens[i + 1]
        if (
            len(a) >= 3 and len(b) >= 3
            and a not in KEYWORD_STOPWORDS
            and b not in KEYWORD_STOPWORDS
        ):
            keywords.add(f"{a} {b}")
    return keywords


def detect_feature_tags(text):
    text = normalize_text(text).lower()
    tags = set()
    for tag, patterns in FEATURE_PATTERNS.items():
        if any(re.search(pattern, text, flags=re.IGNORECASE) for pattern in patterns):
            tags.add(tag)
    return tags


def features_from_text(text):
    tags = detect_feature_tags(text)
    if "media_app" in tags and "usb" in tags:
        tags.add("usb_media")
    if "vin_search" in tags and "diagnostic" in tags:
        tags.add("remote_diagnostic")
    if "bluetooth_phone" in tags and "media_app" in tags:
        tags.add("phone_media")
    return tags


def normalize_command_phrase(text):
    text = normalize_text(text).lower()
    if text == "n/a":
        return ""
    text = re.sub(r"[_\[\]\(\):;,.!?/\\\-]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def extract_vivi_command(text):
    text = normalize_text(text).lower()
    patterns = [
        r"(?:to check command|to verify command|say command|command)\s*[:\-]?\s*(.+)",
        r"vivi.*?command\s*[:\-]?\s*(.+)",
    ]
    for pattern in patterns:
        m = re.search(pattern, text, flags=re.IGNORECASE | re.DOTALL)
        if m:
            phrase = m.group(1)
            phrase = re.split(r"\n\d+\.\s|\n\d+\)|\n\d+\s", phrase)[0]
            phrase = re.split(r"\n\s*\d+\.\d+\s", phrase)[0]
            phrase = re.sub(r"\s+", " ", phrase).strip(" .:-")
            phrase = re.split(r"\b(?:when|if|while|during)\b", phrase, maxsplit=1)[0].strip(" .:-")
            if phrase:
                return normalize_command_phrase(phrase)
    return ""


def assess_row_with_rules(row):
    description = get_field(row, "description")
    purpose = get_field(row, "purpose")
    pre_action = get_field(row, "pre_action")
    action = get_field(row, "action")
    expected = get_field(row, "expected")

    context_text = " ".join([description, purpose, pre_action]).strip()
    steps_text = " ".join([action, expected]).strip()

    vivi_context = "vivi" in context_text.lower()
    if vivi_context:
        purpose_cmd = extract_vivi_command(purpose)
        action_cmd = extract_vivi_command(action)
        expected_cmd = extract_vivi_command(expected)

        # Case 1: command phrase khá»›p giá»¯a Purpose vÃ  Action â†’ MATCH
        if purpose_cmd and action_cmd and (
            purpose_cmd == action_cmd
            or purpose_cmd in action_cmd
            or action_cmd in purpose_cmd
        ):
            return "MATCH", f"vivi command aligned: {purpose_cmd}"

        # Case 2: command phrase khá»›p giá»¯a Purpose vÃ  Expected â†’ MATCH
        if purpose_cmd and expected_cmd and (
            purpose_cmd == expected_cmd
            or purpose_cmd in expected_cmd
            or expected_cmd in purpose_cmd
        ):
            return "MATCH", f"vivi command aligned: {purpose_cmd}"

        # Case 3: Action vÃ  Expected cÃ¹ng verb Ä‘áº§u â†’ MATCH
        if action_cmd and expected_cmd and action_cmd.split(" ")[0] == expected_cmd.split(" ")[0]:
            return "MATCH", f"vivi command aligned: {action_cmd}"

        # Case 4: Extract Ä‘Æ°á»£c command tá»« Purpose/Action nhÆ°ng khÃ´ng khá»›p nhau
        # â†’ KhÃ´ng káº¿t luáº­n MISMATCH vá»™i, Ä‘áº©y sang AI Ä‘á»ƒ phÃ¡n xÃ©t chÃ­nh xÃ¡c hÆ¡n
        # (KhÃ´ng return gÃ¬ â†’ fallback AI)

        # Case 5: KhÃ´ng extract Ä‘Æ°á»£c command nÃ o â†’ Ä‘Ã¢y lÃ  Vivi feature group, Ä‘áº©y AI
        # (KhÃ´ng return gÃ¬ â†’ fallback AI)
        return None, None  # â† Vivi context luÃ´n fallback AI náº¿u rule khÃ´ng cháº¯c

    if not context_text or not steps_text:
        return None, None

    context_tags = features_from_text(context_text)
    step_tags = features_from_text(steps_text)
    context_core = context_tags & CORE_RULE_TAGS
    step_core = step_tags & CORE_RULE_TAGS
    keyword_context = extract_keywords(context_text)
    keyword_steps = extract_keywords(steps_text)
    overlap = keyword_context & keyword_steps

    if context_core and step_core:
        shared_core = context_core & step_core
        if len(shared_core) == 1:
            tag = next(iter(shared_core))
            if STRICT_RULE_MODE:
                if (len(context_core) == 1 and len(step_core) == 1) or (len(shared_core) == 1 and len(overlap) >= 2):
                    return "MATCH", f"shared feature group: {tag}"
            else:
                return "MATCH", f"shared feature group: {tag}"

        if len(context_core) == 1 and len(step_core) == 1 and context_core != step_core:
            return "MISMATCH", f"different feature groups: {', '.join(sorted(context_core))} vs {', '.join(sorted(step_core))}"

    if overlap:
        if not STRICT_RULE_MODE and len(overlap) >= 2:
            return "MATCH", f"shared keywords: {', '.join(sorted(list(overlap))[:4])}"
    else:
        if not STRICT_RULE_MODE and len(keyword_context) >= 4 and len(keyword_steps) >= 4:
            similarity = SequenceMatcher(None, context_text.lower(), steps_text.lower()).ratio()
            if similarity < 0.18 and not context_tags and not step_tags:
                return "MISMATCH", "context and steps look unrelated"

    return None, None


def parse_ai_response(ai_text):
    text = ai_text.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
        text = re.sub(r"\s*```$", "", text)

    try:
        data = json.loads(text)
        status = str(data.get("status", "ERROR")).strip().upper()
        reason = str(data.get("reason", "")).strip()
        if status in {"MATCH", "MISMATCH"}:
            return status, reason or "No reason returned"
    except Exception:
        pass

    json_start = text.find("{")
    json_end = text.rfind("}")
    if json_start != -1 and json_end != -1 and json_end > json_start:
        try:
            data = json.loads(text[json_start : json_end + 1])
            status = str(data.get("status", "ERROR")).strip().upper()
            reason = str(data.get("reason", "")).strip()
            if status in {"MATCH", "MISMATCH"}:
                return status, reason or "No reason returned"
        except Exception:
            pass

    status, reason = "ERROR", "Unable to parse model response"
    for line in text.splitlines():
        line = line.strip()
        if line.upper().startswith("STATUS:"):
            status = line.split(":", 1)[1].strip().upper()
        elif line.upper().startswith("REASON:"):
            reason = line.split(":", 1)[1].strip()
    return status, reason


def is_all_nan_row(row):
    """
    Kiá»ƒm tra xem dÃ²ng cÃ³ bá»‹ NaN/rá»—ng á»Ÿ táº¥t cáº£ cÃ¡c field quan trá»ng khÃ´ng.
    Náº¿u Ä‘Ãºng â†’ khÃ´ng cáº§n gá»i AI, Ä‘Ã¡nh tháº³ng MISMATCH + remove.
    """
    key_fields = ["description", "purpose", "action", "expected"]
    values = [get_field(row, f) for f in key_fields]
    return all(v in ("N/A", "", "nan") for v in values)


def analyze_row(row):
    # BÆ°á»›c 0: Náº¿u toÃ n bá»™ field quan trá»ng Ä‘á»u NaN â†’ remove ngay, khÃ´ng gá»i AI
    if is_all_nan_row(row):
        return "MISMATCH", "RULE: All key fields are empty/NaN â€” row skipped", "RULE"

    rule_status, rule_reason = assess_row_with_rules(row)
    if rule_status in {"MATCH", "MISMATCH"}:
        return rule_status, f"RULE: {rule_reason}", "RULE"

    # Cáº¯t ngáº¯n Description trÆ°á»›c khi Ä‘Æ°a vÃ o prompt
    # â†’ AI chá»‰ dÃ¹ng Ä‘á»ƒ hiá»ƒu domain, khÃ´ng bá»‹ anchor vÃ o ná»™i dung boilerplate dÃ i
    description_full = get_field(row, "description")
    description_short = truncate_description(description_full, max_chars=300)

    prompt = PROMPT_TEMPLATE.format(
        description_short=description_short,
        purpose=get_field(row, "purpose"),
        pre_action=get_field(row, "pre_action"),
        action=get_field(row, "action"),
        expected=get_field(row, "expected"),
    )

    try:
        url = f"https://generativelanguage.googleapis.com/v1/models/{MODEL_NAME}:generateContent?key={GEMINI_API_KEY}"
        payload = {
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {
                "temperature": 0.0,
                "maxOutputTokens": 512,
            },
        }

        response = requests.post(url, json=payload, verify=False, timeout=30)
        if response.status_code != 200:
            return "ERROR", f"HTTP {response.status_code}: {response.text}", "ERROR"

        result = response.json()
        ai_text = result["candidates"][0]["content"]["parts"][0]["text"]
        status, reason = parse_ai_response(ai_text)
        return status, reason, "AI"
    except Exception as e:
        return "ERROR", f"API call failed: {str(e)}", "ERROR"


def main():
    print(f"Äang kiá»ƒm tra Ä‘Æ°á»ng dáº«n: {BASE}")
    # Táº¡o thÆ° má»¥c Ä‘áº§u ra náº¿u chÆ°a cÃ³
    DIR_CLEAN.mkdir(parents=True, exist_ok=True)

    print("BÆ°á»›c 1: Äá»c vÃ  lÃ m sáº¡ch dá»¯ liá»‡u...")
    df = pd.read_excel(FILE_INPUT)
    
    # Kiá»ƒm tra vÃ  lÃ m sáº¡ch ID hoáº·c cÃ¡c cá»™t tham chiáº¿u tÆ°Æ¡ng Ä‘Æ°Æ¡ng
    for col in ["ID", "FIP References", "System Req"]:
        if col in df.columns:
            df[col] = df[col].apply(clean_id)

    # Láº¥y tÃªn file Ä‘áº§u vÃ o (khÃ´ng bao gá»“m Ä‘uÃ´i .xlsx)
    input_stem = FILE_INPUT.stem

    print("BÆ°á»›c 2: AI Ä‘ang phÃ¢n tÃ­ch...")
    statuses, reasons, sources = [], [], []
    for idx, row in df.iterrows():
        status, reason, source = analyze_row(row)
        statuses.append(status)
        reasons.append(reason)
        sources.append(source)
        print(f"  [{idx + 1}/{len(df)}] {status} [{source}] - {reason}")

    df["AI_Status"] = statuses
    df["AI_Reason"] = reasons
    df["Decision_Source"] = sources

    print("BÆ°á»›c 3: Xuáº¥t káº¿t quáº£...")
    # MATCH â†’ keep | MISMATCH hoáº·c ERROR â†’ remove
    df["status"] = df["AI_Status"].apply(lambda x: "keep" if x == "MATCH" else "remove")
    
    # LÆ°u file gá»™p duy nháº¥t vÃ o thÆ° má»¥c Data_Cleaned
    final_output_path = DIR_CLEAN / f"{input_stem}_done.xlsx"
    df.to_excel(final_output_path, index=False)
    print(f"HoÃ n thÃ nh. ÄÃ£ lÆ°u káº¿t quáº£ táº¡i: {final_output_path}")


if __name__ == "__main__":
    main()
