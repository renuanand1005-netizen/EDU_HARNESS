"""
gatekeeper.py — EduHarness Content Quality Gatekeeper Agent
------------------------------------------------------------
Reads every .docx file from the `content_library` folder,
detects its type (Case Study or Post-Read), validates it
against predefined content standards, and prints a report.

Dependencies:
    pip install python-docx
"""

import os
from docx import Document
from ai_reviewer import review_document


# ---------------------------------------------------------------------------
# SECTION 1 — CONFIGURATION
# ---------------------------------------------------------------------------

# Folder that contains all the Word documents to validate
CONTENT_LIBRARY = "content_library"

# ---------------------------------------------------------------------------
# Required sections for each document type.
# These are the exact heading strings the validator will search for
# (case-insensitive, partial match is allowed — see `section_exists()`).
# ---------------------------------------------------------------------------

####CASE_STUDY_REQUIRED_SECTIONS = [
    ##"Introduction",
   ## "Portfolio",           # matches "Portfolio / Product Overview"
   ## "Capabilities",
    ##"Measured Outcomes",
   ## "Governance",          # matches "Governance, IP & Legal Context"
    ##"Risks & Pitfalls",
    ##"Deployment Patterns",
    ##"Key Metrics & KPIs",
    ##"Customer Examples",
    ##"Road Map Generation",
   ## "Industry Application",
  ##  "Conclusion",
    ##"References",
##

#CASE_STUDY_REQUIRED_SECTIONS= [
   # "Introduction",
  #  "Challenge",
    #"Approach",
   # "Implementation",
    #"Outcomes",
    #"Discussion",
   # "Key Takeaways",
   # "Sources"
#]

CASE_STUDY_REQUIRED_SECTIONS = [
    "Why This Story Matters",
    "The Early Challenge",
    "Scaling Prediction",
    "What Happens When",
    "Turning Points",
    "Outcomes",
    "Discussion Anchors",
    "Sources"
]

##POST_READ_REQUIRED_SECTIONS = [
   # "Building Blocks",     # matches "Building Blocks / Core Algorithms"
  #3  "Beyond the Basics",   # matches "Beyond the Basics / Advanced Techniques"
  #  "Measuring Success",   # matches "Measuring Success / Evaluation Metrics"
   # "Feature Engineering",
   # "Navigating the Pitfalls",
    #"Additional Readings",
    #]

###POST_READ_REQUIRED_SECTIONS = {
   # "Advanced Section": [
      #  "Beyond the Basics",
     #   "Advanced Techniques",
      #  "Future Trends"
  #  ],

   # "Use Cases Section": [
     #   "Real-World Use Cases",
       # "Industry Use Cases"
  #  ],

  #  "Recent Developments Section": [
  #      "Recent Developments"
   # ],

   # "Reference Section": [
    #    "Additional Readings",
   #     "Further References",
     #   "References"
   # ]
#}

POST_READ_REQUIRED_SECTIONS = [
    "Beyond the Basics",
    "Real-World Use Cases",
    "Recent Developments",
    "Additional Readings"
]


# ---------------------------------------------------------------------------
# SECTION 2 — HELPER FUNCTIONS
# ---------------------------------------------------------------------------

def detect_doc_type(filename):
    """
    Detect whether a document is a Case Study or a Post-Read
    by looking at keywords in the filename.

    Args:
        filename (str): The name of the .docx file (no path).

    Returns:
        str: "CASE STUDY", "POST READ", or "UNKNOWN"
    """
    lower = filename.lower()

    if "case" in lower:
        return "CASE STUDY"
    elif "post" in lower:
        return "POST READ"
    else:
        return "UNKNOWN"


def extract_text_from_docx(filepath):
    """
    Open a .docx file and return a list of all paragraph strings.
    Empty paragraphs (blank lines) are included so we don't lose structure.

    Args:
        filepath (str): Full path to the .docx file.

    Returns:
        list[str]: Every paragraph in the document, in reading order.
    """
    doc = Document(filepath)
    paragraphs = [para.text for para in doc.paragraphs]
    return paragraphs


def section_exists(paragraphs, section_name):
    """
    Check whether a section heading appears anywhere in the document.

    The match is case-insensitive and uses 'contains' (substring match),
    so "Governance" will match "Governance, IP & Legal Context".

    Args:
        paragraphs (list[str]): All paragraphs extracted from the document.
        section_name (str): The section keyword to search for.

    Returns:
        bool: True if the section is found, False otherwise.
    """
    section_lower = section_name.lower()
    for para in paragraphs:
        if section_lower in para.lower():
            return True
    return False


def get_section_text(paragraphs, section_name, next_section_names=None):
    """
    Extract all text that belongs to a specific section.

    The function finds the line where the section heading appears and
    collects every paragraph after it — stopping when it hits another
    known heading (if `next_section_names` is provided).

    Args:
        paragraphs (list[str]): All paragraphs from the document.
        section_name (str): The section heading to start collecting from.
        next_section_names (list[str] | None): Headings that mark the end
            of this section. If None, collects until end of document.

    Returns:
        list[str]: Paragraphs that belong to the requested section.
    """
    section_lower = section_name.lower()
    collecting = False
    section_text = []

    for para in paragraphs:
        para_lower = para.lower()

        # Start collecting once we reach the target heading
        if section_lower in para_lower:
            collecting = True
            continue  # skip the heading line itself

        if collecting:
            # Stop collecting if we hit another section heading
            if next_section_names:
                hit_next = any(
                    ns.lower() in para_lower for ns in next_section_names
                )
                if hit_next:
                    break
            section_text.append(para)

    return section_text


def count_list_items(section_paragraphs):
    """
    Count meaningful (non-empty) items inside a section.

    In a Word document, each bullet point or numbered list entry is
    typically its own paragraph. We count paragraphs that have actual
    content (not blank lines).

    Args:
        section_paragraphs (list[str]): Paragraphs from a single section.

    Returns:
        int: Number of non-empty paragraphs, treated as individual items.
    """
    return sum(1 for line in section_paragraphs if line.strip())


# ---------------------------------------------------------------------------
# SECTION 3 — VALIDATION FUNCTIONS
# ---------------------------------------------------------------------------

def validate_case_study(paragraphs):
    """
    Run all validation checks for a Case Study document.

    Checks:
        1. All required sections are present.
        2. At least 5 risks in "Risks & Pitfalls".
        3. At least 5 KPIs in "Key Metrics & KPIs".
        4. At least 6 customer examples in "Customer Examples".
        5. References section exists.

    Args:
        paragraphs (list[str]): All paragraphs from the document.

    Returns:
        tuple:
            - missing_sections (list[str])
            - additional_failures (list[str])
            - passed (bool)
    """
    missing_sections = []
    additional_failures = []

    # --- Check 1: Required sections ---
    for section in CASE_STUDY_REQUIRED_SECTIONS:
        if not section_exists(paragraphs, section):
            missing_sections.append(section)

    # --- Check 2: Risks & Pitfalls — need at least 5 ---
    risks_text = get_section_text(
        paragraphs,
        "Risks & Pitfalls",
        next_section_names=["Deployment Patterns"]
    )
    risk_count = count_list_items(risks_text)
    if risk_count < 5:
        additional_failures.append(
            f"fewer than 5 risks in 'Risks & Pitfalls' (found {risk_count})"
        )

    # --- Check 3: Key Metrics & KPIs — need at least 5 ---
    kpi_text = get_section_text(
        paragraphs,
        "Key Metrics & KPIs",
        next_section_names=["Customer Examples"]
    )
    kpi_count = count_list_items(kpi_text)
    if kpi_count < 5:
        additional_failures.append(
            f"fewer than 5 KPIs in 'Key Metrics & KPIs' (found {kpi_count})"
        )

    # --- Check 4: Customer Examples — need at least 6 ---
    examples_text = get_section_text(
        paragraphs,
        "Customer Examples",
        next_section_names=["Road Map Generation"]
    )
    example_count = count_list_items(examples_text)
    if example_count < 6:
        additional_failures.append(
            f"fewer than 6 customer examples in 'Customer Examples' (found {example_count})"
        )

    # --- Check 5: References section must exist ---
    if not section_exists(paragraphs, "References"):
        additional_failures.append("'References' section is missing")

    # A document passes only if there are zero issues
    passed = (len(missing_sections) == 0 and len(additional_failures) == 0)

    return missing_sections, additional_failures, passed


def validate_post_read(paragraphs):
    """
    Run all validation checks for a Post-Read document.

    Checks:
        1. All required sections are present.
        2. At least 3 pitfalls in "Navigating the Pitfalls".
        3. Additional Readings section exists.

    Args:
        paragraphs (list[str]): All paragraphs from the document.

    Returns:
        tuple:
            - missing_sections (list[str])
            - additional_failures (list[str])
            - passed (bool)
    """
    missing_sections = []
    additional_failures = []

    # --- Check 1: Required sections ---
    for section in POST_READ_REQUIRED_SECTIONS:
        if not section_exists(paragraphs, section):
            missing_sections.append(section)

    # --- Check 2: Navigating the Pitfalls — need at least 3 ---
    pitfalls_text = get_section_text(
        paragraphs,
        "Navigating the Pitfalls",
        next_section_names=["Additional Readings"]
    )
    pitfall_count = count_list_items(pitfalls_text)
    if pitfall_count < 3:
        additional_failures.append(
            f"fewer than 3 pitfalls in 'Navigating the Pitfalls' (found {pitfall_count})"
        )

    # --- Check 3: Additional Readings must exist ---
    if not section_exists(paragraphs, "Additional Readings"):
        additional_failures.append("'Additional Readings' section is missing")

    passed = (len(missing_sections) == 0 and len(additional_failures) == 0)

    return missing_sections, additional_failures, passed


# ---------------------------------------------------------------------------
# SECTION 4 — REPORT PRINTER
# ---------------------------------------------------------------------------

def print_report(filename, doc_type, missing_sections, additional_failures, passed):
    """
    Print a clean, formatted validation report for one document.

    Args:
        filename (str): Name of the .docx file.
        doc_type (str): "CASE STUDY", "POST READ", or "UNKNOWN".
        missing_sections (list[str]): Section headings that were not found.
        additional_failures (list[str]): Extra validation failures.
        passed (bool): True if the document passed all checks.
    """
    status = "PASS" if passed else "FAIL"

    print("=" * 50)
    print(f"DOCUMENT : {filename}")
    print(f"TYPE     : {doc_type}")
    print(f"STATUS   : {status}")

    if missing_sections:
        print("\nMissing Sections:")
        for section in missing_sections:
            print(f"  • {section}")

    if additional_failures:
        print("\nAdditional Validation Failures:")
        for failure in additional_failures:
            print(f"  • {failure}")

    # If everything passed, show a clean success note
    if passed:
        print("\n  All checks passed. Document is approved.")

    print()  # blank line between reports


# ---------------------------------------------------------------------------
# SECTION 5 — MAIN ORCHESTRATOR
# ---------------------------------------------------------------------------

def run_gatekeeper():
    """
    Main entry point for the Gatekeeper Agent.

    Steps:
        1. Locate the content_library folder.
        2. Loop through every .docx file inside it.
        3. Detect document type from filename.
        4. Extract all paragraphs.
        5. Run the appropriate validation.
        6. Print the report.
    """

    # Check that the content_library folder actually exists
    if not os.path.isdir(CONTENT_LIBRARY):
        print(f"ERROR: Folder '{CONTENT_LIBRARY}' not found.")
        print("Please create it and place your .docx files inside.")
        return

    # Collect all .docx files in the folder (ignoring sub-folders)
    docx_files = [
        f for f in os.listdir(CONTENT_LIBRARY)
        if f.lower().endswith(".docx")
    ]

    if not docx_files:
        print(f"No .docx files found in '{CONTENT_LIBRARY}'.")
        return

    print(f"\nEduHarness Gatekeeper — validating {len(docx_files)} document(s)...\n")

    # Process each document one by one
    for filename in sorted(docx_files):
        filepath = os.path.join(CONTENT_LIBRARY, filename)

        # Step A: Detect document type
        doc_type = detect_doc_type(filename)

        # Step B: Extract all paragraphs from the .docx
        try:
            paragraphs = extract_text_from_docx(filepath)
            content = "\n".join(paragraphs)
        except Exception as e:
            print(f"ERROR reading '{filename}': {e}\n")
            continue

        # Step C: Run the correct validation based on document type
        if doc_type == "CASE STUDY":
            missing, failures, passed = validate_case_study(paragraphs)

        elif doc_type == "POST READ":
            missing, failures, passed = validate_post_read(paragraphs)

        else:
            # Unknown type — cannot validate, skip with a warning
            print("=" * 50)
            print(f"DOCUMENT : {filename}")
            print(f"TYPE     : UNKNOWN — skipped (filename must contain 'case' or 'post')")
            print()
            continue

        # Step D: Print the validation report
        print_report(filename, doc_type, missing, failures, passed)
        print("\nAI REVIEW")
        print("-" * 50)
        ai_feedback = review_document(content[:1000])
        print(ai_feedback)
        with open("reports/ai_review.txt", "a", encoding="utf-8") as f:
            f.write("=" * 60 + "\n")
            f.write(f"DOCUMENT: {filename}\n")
            f.write("=" * 60 + "\n\n")
            f.write(ai_feedback)
            f.write("\n\n")


# ---------------------------------------------------------------------------
# ENTRY POINT
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    run_gatekeeper()