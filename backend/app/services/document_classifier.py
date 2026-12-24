
import re

from app.services.template_analyser_v2 import get_alignment


def clean_text(text):
    return " ".join(text.split()).strip()


def is_heading(text):
    patterns = [
        r"^[IVXLCDM]+\.\s+.+",
        r"^\d+(\.\d+)*\.?\s+[A-Z].+",
    ]
    return any(re.match(p, text) for p in patterns)


def is_subheading(text):
    return bool(
        re.match(r"^[A-Z]\.\s+[A-Z].+", text)
    )


def is_abstract(text):
    return bool(re.match(r"^abstract\b", text, re.I))


def is_keywords(text):
    return bool(
        re.match(r"^(index terms|keywords)\b", text, re.I)
    )


def is_references(text):
    return bool(
        re.match(
            r"^(references|bibliography|works cited)\s*$",
            text,
            re.I
        )
    )


def is_reference_entry(text):
    return bool(re.match(r"^\[\d+\]", text))


def is_caption(text):
    return bool(
        re.match(r"^(fig(?:ure)?\.?|table)\s*\d+", text, re.I)
    )


def is_special_heading(text):
    special = {
        "appendix",
        "acknowledgment",
        "acknowledgement",
        "conclusion",
        "conclusions",
        "declarations",
        "ethics statements",
        "funding",
        "data availability",
        "conflict of interest",
        "conflicts of interest",
        "future work",
        "future scope",
        "future scopes",
    }
    return text.lower().rstrip(":") in special


def has_large_font(paragraph, minimum=16):
    return any(
        run.font.size and run.font.size.pt >= minimum
        for run in paragraph.runs
    )


def has_bold_text(paragraph):
    return any(run.bold is True for run in paragraph.runs)


def looks_like_heading(paragraph, text):
    """Identify unnumbered academic headings conservatively."""

    if len(text) > 110:
        return False

    if text.endswith((".", "?", "!", ";")):
        return False

    if is_special_heading(text):
        return True

    if is_subheading(text):
        return True

    if has_bold_text(paragraph):
        return True

    # Short title-case phrases are possible headings.
    words = text.split()

    if 1 <= len(words) <= 12:
        capitalized = sum(
            word[0].isupper()
            for word in words
            if word and word[0].isalpha()
        )

        if capitalized >= max(1, len(words) * 0.6):
            return True

    return False


def classify_document(document):
    paragraphs = document.paragraphs

    nonempty = [
        (index, paragraph, clean_text(paragraph.text))
        for index, paragraph in enumerate(paragraphs)
        if clean_text(paragraph.text)
    ]

    results = []

    abstract_index = next(
        (
            position
            for position, (_, _, text) in enumerate(nonempty)
            if is_abstract(text)
        ),
        None
    )

    references_index = next(
        (
            position
            for position, (_, _, text) in enumerate(nonempty)
            if is_references(text)
        ),
        None
    )

    title_assigned = False
    abstract_found = False
    main_content_started = False
    references_found = False

    for position, (index, paragraph, text) in enumerate(nonempty):

        alignment = get_alignment(paragraph)

        # Reference section
        if is_references(text):
            role = "references_heading"
            references_found = True

        elif references_found or (
            references_index is not None
            and position > references_index
        ):
            role = (
                "reference"
                if is_reference_entry(text)
                or len(text) > 30
                else "reference_note"
            )
            references_found = True

        # Captions
        elif is_caption(text):
            role = "caption"

        # Abstract and keywords
        elif is_abstract(text):
            role = "abstract"
            abstract_found = True

        elif is_keywords(text):
            role = "keywords"

        # Front matter before the abstract
        elif abstract_index is not None and position < abstract_index:

            if not title_assigned and (
                has_large_font(paragraph)
                or (
                    alignment == "center"
                    and len(text) < 250
                    and position <= 2
                )
            ):
                role = "title"
                title_assigned = True

            elif (
                "@" in text
                or "corresponding author" in text.lower()
            ):
                role = "author_metadata"

            elif (
                alignment == "center"
                or re.match(
                    r"^\d+\s+(member|research scholar|student)",
                    text,
                    re.I
                )
            ):
                role = "author_or_affiliation"

            elif (
                position <4
                and len(text) < 180
                and not text.endswith((".","?","!"))
            ):
                role = "author_or_affiliation"
            else:
                role = "front_matter"

        # Main content after abstract/keywords
        elif abstract_found:
            main_content_started = True

            if is_heading(text) or is_special_heading(text):
                role = "main_heading"

            elif is_subheading(text):
                role = "subheading"

            elif looks_like_heading(paragraph, text):
                role = "subheading"

            else:
                role = "body"

        # Fallback
        elif is_heading(text):
            role = "main_heading"

        else:
            role = "body"

        results.append({
            "index": index,
            "text": text[:200],
            "role": role,
            "alignment": alignment,
        })

    return results
