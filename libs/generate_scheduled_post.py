"""Generate a `.docx` draft whose filename encodes its target publication slot.

The filename format `___DD_MM_YYYY__HH_MM.docx` is the contract consumed by
`post_on_linkedin.check_documents_every_hour`. Do not change it without
updating the parser there as well.
"""

from __future__ import annotations

import datetime
from pathlib import Path

from docx import Document
from termcolor import colored

DATE_FORMAT = "%d-%m-%Y"
TIME_FORMAT = "%H:%M"


def generate_initial_docx(input_date: str, input_hour: str) -> Path:
    """Create the placeholder `.docx` and return the resulting path.

    The body is intentionally minimal: the user is expected to overwrite the
    paragraphs with their actual post text. Keep in mind that the LinkedIn
    UGC `shareCommentary` field accepts up to 3000 plain-text characters
    (newlines included).
    """
    document = Document()

    document.add_heading("Post généré automatiquement par Tansoftware", 0)
    document.add_paragraph(
        "Vous pouvez désormais éditer ce document afin qu'il puisse être posté "
        "automatiquement sur LinkedIn. Limite : 3000 caractères. Le formatage "
        "Word (gras, italique, listes, images) n'est pas conservé : seul le "
        "texte des paragraphes est extrait avant l'envoi."
    )
    document.add_page_break()

    document_formated_name = str(input_date.replace("-", "_")) + "__" + str(input_hour.replace(":", "_"))

    scheduled_posts_dir = Path("./scheduled_posts")
    scheduled_posts_dir.mkdir(exist_ok=True)
    document_path = scheduled_posts_dir / f"___{document_formated_name}.docx"
    document.save(document_path)

    text = "Le document : " + document_path.name + ", a été généré dans le répertoire scheduled_posts"
    separator_aligned_to_text = "-" * (len(text) + 4)

    print(colored(f"\n{separator_aligned_to_text}", "yellow"))
    print(colored(f" {text}", "yellow"))
    print(colored(f"{separator_aligned_to_text}\n", "yellow"))
    print(colored("\nSi l'outil ne tourne pas en tâche de fond, pensez à le lancer avec la commande :", "blue"))
    print(colored("- python main.py", "red"))
    print(colored("\nPuis selectionner le choix : 2", "blue"))

    return document_path


def question_datetime(fmt: str, question: str, default: str) -> str:
    """Prompt the user for a date/time string and validate it against `fmt`.

    Loops until the input parses successfully. Recursion is bounded in
    practice by user attention; we keep it for code-readability.
    """
    input_datetime = (
        input(
            colored("\n " + question + " (au format " + default + ") ? ", "green")
            + colored("[Appuyez sur entrer pour mettre la valeur par défaut]", "blue")
            + colored(" : ", "green")
        )
        or default
    )

    try:
        datetime.datetime.strptime(input_datetime, fmt)
        return input_datetime
    except ValueError:
        error_msg = "\n Le format n'est pas valide, il doit être du type : " + default + "\n"
        print(colored(error_msg, "red"))
        return question_datetime(fmt, question, default)


def questions() -> Path:
    input_date = question_datetime(
        DATE_FORMAT, "A quelle date voulez vous l'envoyer", datetime.datetime.now().strftime(DATE_FORMAT)
    )
    input_hour = question_datetime(
        TIME_FORMAT, "A quelle heure voulez vous l'envoyer", datetime.datetime.now().strftime(TIME_FORMAT)
    )

    return generate_initial_docx(input_date, input_hour)


def init() -> None:
    questions()
