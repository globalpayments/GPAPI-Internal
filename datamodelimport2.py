import pandas as pd
import os
import re

# Load Excel file
excel_file = pd.ExcelFile("datamodel.xlsx")

print("Sheets found:")
print(excel_file.sheet_names)


def write_file(folder, filename, lines):
    os.makedirs(folder, exist_ok=True)

    filepath = os.path.join(folder, f"{filename}.yaml")

    print(f"Writing: {filepath}")

    with open(filepath, "w", encoding="utf-8") as f:
        f.writelines(lines)


def clean_text(value):
    text = str(value).replace("\n", " ").strip()
    # Some cells use a leading ">" as the sheet author's own "text
    # continues below" marker. It isn't meant to be visible content, and
    # it's also a reserved YAML block-scalar indicator, so strip it.
    text = re.sub(r"^>\s*", "", text)
    return re.sub(r"\s+", " ", text).strip()


def clean_description(value):
    # Like clean_text, but preserves line breaks so multi-paragraph /
    # bulleted descriptions can be emitted as a real YAML block scalar
    # instead of being flattened into one run-on line.
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    # Strip a leading author-marker at the very start of the description:
    # '>' ("text continues below") or '*' (footnote marker, e.g. "*UK only").
    # Anchored to the start of the whole cell, so it never touches the '*'
    # that begins bullet lines inside a multi-line list.
    text = re.sub(r"^[>*]\s*\n?", "", text.strip())

    lines = [re.sub(r"\s+", " ", ln).strip() for ln in text.split("\n")]
    lines = [ln for ln in lines if ln]

    if len(lines) <= 1:
        return lines[0] if lines else ""
    return lines


DATE_LIKE_RE = re.compile(
    r"^\d{4}-\d{2}-\d{2}([T ]\d{2}:\d{2}(:\d{2}(\.\d+)?)?Z?)?$|^\d{1,2}:\d{2}$"
)

# YAML 1.1 parsers (e.g. PyYAML's safe_load) treat these words, in any of
# these cases, as booleans rather than strings when left unquoted.
YAML_BOOL_LIKE = {
    "y", "n", "yes", "no", "true", "false", "on", "off"
}


def needs_quoting(value):
    stripped = value.strip("'\"")
    if stripped.isdigit() or DATE_LIKE_RE.match(stripped):
        return True
    if stripped.lower() in YAML_BOOL_LIKE:
        return True
    return False


def quote_value(value):
    stripped = value.strip("'\"")
    return f'"{stripped}"' if needs_quoting(value) else value


def format_example(type_, example):
    # If a string-type example is purely numeric, looks like a date/time,
    # or is a YAML 1.1 boolean-like word (yes/no/true/false/on/off), wrap
    # it in quotes so YAML doesn't reinterpret it as an int, float,
    # timestamp, or boolean. Strips any stray quote/apostrophe characters
    # already present in the source cell first (the sheet has
    # inconsistent conventions, e.g. "424242" vs 424242').
    if type_ == "string":
        return quote_value(example)
    return example


# A single-line plain (unquoted) YAML scalar is INVALID/ambiguous when it
# contains a ": " or trailing ":" (read as a mapping), a " #" (read as a
# comment), or starts with a YAML indicator character. The sheet's prose
# descriptions routinely contain ": " (e.g. "...Note for European
# merchants: This field is mandatory for SCA."), which made the emitted
# file unparseable. Detect these and emit the value double-quoted instead.
_YAML_PLAIN_UNSAFE = re.compile(r":(\s|$)|(^|\s)#|^[!&*\[\]{}>|@`%\"'?,]|^[-?:](\s|$)")


def plain_unsafe(value):
    return bool(value) and bool(_YAML_PLAIN_UNSAFE.search(value))


def dquote(value):
    # Minimal valid YAML double-quoted scalar: only backslash and double
    # quote need escaping; ": ", "#", apostrophes etc. are all safe inside.
    return '"' + value.replace("\\", "\\\\").replace('"', '\\"') + '"'


def render_scalar(value):
    # Render a single-line scalar safely: leave it bare when it is a valid
    # plain scalar (so already-correct output is byte-for-byte unchanged),
    # otherwise double-quote it. Assumes numeric/date/bool quoting has NOT
    # already been applied (call on raw text).
    if value == "":
        return value
    return dquote(value) if plain_unsafe(value) else value


# Converts:
# ACCESS_TOKEN -> Access_Token
# RISK_ASSESSMENTS -> Risk_Assessments
def format_folder_name(sheet_name):
    # Sheet names can contain characters that are unsafe or awkward in
    # folder paths (e.g. "PROFILES(EMBEDDED)"). Strip anything that
    # isn't alphanumeric or an underscore before formatting.
    clean = re.sub(r"[^A-Za-z0-9_]+", "_", sheet_name)
    clean = re.sub(r"_+", "_", clean).strip("_")
    return "_".join(word.capitalize() for word in clean.split("_"))


def writecomponent(type_, description, example, enums, format_, minimum=None, maximum=None, default=None):
    lines = []

    lines.append(f"type: {type_}\n")

    if description:
        if isinstance(description, list):
            lines.append("description: |\n")
            for line in description:
                lines.append(f"  {line}\n")
        else:
            lines.append(f"description: {render_scalar(description)}\n")

    if example:
        if type_ == "array":
            # The sheet's own convention types array examples with
            # literal square brackets (e.g. "[CHIP, SWIPE]") as a
            # human-readable hint. Strip them here since we already
            # wrap the value in real YAML list syntax below.
            example = example.strip()
            if example.startswith("[") and example.endswith("]"):
                example = example[1:-1].strip()
            # A bracketed example like "[CHIP, SWIPE]" is a comma-separated
            # list of values; emit each as its own YAML list item rather than
            # one run-on "- CHIP, SWIPE" line (which for a quoted CSV is also
            # invalid YAML).
            parts = [p.strip().strip('"').strip("'").strip()
                     for p in example.split(",")]
            parts = [p for p in parts if p]
            lines.append("example:\n")
            for p in parts:
                # quote numeric/date/bool-like items so they stay strings
                lines.append(f"  - {quote_value(p)}\n")
        else:
            example = format_example(type_, example)
            # format_example only quotes numeric/date/bool-like string
            # examples; also guard structurally-unsafe text (": ", "#", ...).
            if type_ == "string" and not example.startswith('"') and plain_unsafe(example):
                example = dquote(example)
            lines.append(f"example: {example}\n")

    if format_:
        lines.append(f"format: {format_}\n")

    if default:
        lines.append(f"default: {quote_value(default)}\n")

    if type_ == "array":
        lines.append("items:\n")
        lines.append("  type: string\n")

    if enums:
        values = [v.strip() for v in str(enums).split("|")]
        values = [v for v in values if v]
        values = [quote_value(v) for v in values]

        if type_ == "array":
            lines.append("  enum:\n")
            for v in values:
                lines.append(f"    - {v}\n")
        else:
            lines.append("enum:\n")
            for v in values:
                lines.append(f"  - {v}\n")

    if type_ == "number":
        if minimum:
            lines.append(f"minimum: {minimum}\n")
        if maximum:
            lines.append(f"maximum: {maximum}\n")
    else:
        if minimum:
            lines.append(f"minLength: {minimum}\n")
        if maximum:
            lines.append(f"maxLength: {maximum}\n")

    lines.append("\n")

    return lines


def safe_get(row, index):
    if index >= len(row):
        return ""
    return row.iloc[index]


# Process every sheet
# Sheets that aren't real resources: templates, notes, and empty scratch
# tabs. Skip these outright rather than relying on them accidentally
# having too few columns to produce output.
SKIP_SHEETS = {"SHEET65", "SHEET66", "SHEET67"}

for sheet_name in excel_file.sheet_names:

    if sheet_name.strip().upper() in SKIP_SHEETS or sheet_name.strip().startswith("<"):
        continue

    print(f"\nProcessing sheet: {sheet_name}")

    # keep_default_na=False: do NOT let pandas coerce literal cell values like
    # "NA"/"NULL"/"N/A" into NaN (they are real values, e.g. region_code example "NA").
    df = excel_file.parse(sheet_name, header=None, keep_default_na=False)

    level = 0
    currentobjs = []
    current_model_lines = []
    current_filename = None

    folder_name = format_folder_name(sheet_name)
    folder = os.path.join("Data-Dict", folder_name)

    for _, row in df.iterrows():

        row = row.fillna("")

        # -----------------------------
        # Naming / nesting logic
        # -----------------------------

        if safe_get(row, 2) != "":
            name = clean_text(safe_get(row, 2))
            level = 0
            currentobjs = []

        elif safe_get(row, 3) != "" and level > 1:
            name = clean_text(safe_get(row, 3))

            if currentobjs:
                currentobjs.pop()

            while len(currentobjs) > 1:
                currentobjs.pop()

            level = 1

        elif safe_get(row, 4) != "" and level > 2:
            name = clean_text(safe_get(row, 4))

            if currentobjs:
                currentobjs.pop()

            level = 2

        else:
            name = clean_text(safe_get(row, 2 + level))

        if not name:
            continue

        # -----------------------------
        # Build title
        # -----------------------------

        if len(currentobjs) == 0:
            title = f"{name}_{sheet_name}.{name}"
        else:
            path = ".".join(currentobjs)
            title = f"{name}_{sheet_name}.{path}.{name}"

        title = clean_text(title)

        # -----------------------------
        # Production filter
        # -----------------------------

        status = clean_text(safe_get(row, 0))

        if status in [
            "Production",
            "Production - Under Review"
        ]:

            type_raw = clean_text(safe_get(row, 8)).lower()

            description = clean_description(safe_get(row, 7))
            example = clean_text(safe_get(row, 9))
            enums = clean_text(safe_get(row, 10))
            minimum = clean_text(safe_get(row, 11))
            maximum = clean_text(safe_get(row, 12))
            default = clean_text(safe_get(row, 14))

            # Save previous file
            if current_filename and current_model_lines:
                write_file(
                    folder,
                    current_filename,
                    current_model_lines
                )
                current_model_lines = []

            current_filename = title

            # -----------------------------
            # Type handling
            # -----------------------------

            if "object" in type_raw:
                level += 1
                currentobjs.append(name)
                continue

            elif "array" in type_raw:
                lines = writecomponent(
                    "array",
                    description,
                    example,
                    enums,
                    None,
                    minimum,
                    maximum,
                    default
                )

            elif "enum" in type_raw:
                lines = writecomponent(
                    "string",
                    description,
                    example,
                    enums,
                    None,
                    minimum,
                    maximum,
                    default
                )

            elif "date-time" in type_raw or "datetime" in type_raw:
                lines = writecomponent(
                    "string",
                    description,
                    example,
                    None,
                    "date-time",
                    minimum,
                    maximum,
                    default
                )

            elif "time" in type_raw:
                # e.g. sheet type "string:time" / "string;time"
                lines = writecomponent(
                    "string",
                    description,
                    example,
                    None,
                    "time",
                    minimum,
                    maximum,
                    default
                )

            elif "number" in type_raw:
                lines = writecomponent(
                    "number",
                    description,
                    example,
                    None,
                    None,
                    minimum,
                    maximum,
                    default
                )

            else:
                lines = writecomponent(
                    "string",
                    description,
                    example,
                    None,
                    None,
                    minimum,
                    maximum,
                    default
                )

            current_model_lines.extend(lines)

    # Write final file for sheet
    if current_filename and current_model_lines:
        write_file(
            folder,
            current_filename,
            current_model_lines
        )

print("\n✅ Done: YAML files generated")