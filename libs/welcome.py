"""Welcome screen and main menu prompt for the CLI."""

from __future__ import annotations

import termcolor

# Note: we deliberately do NOT set `sys.tracebacklimit = 0` here. Hiding
# tracebacks makes novice debugging painful when an unhandled exception
# bubbles up from `requests` or `python-docx`. Errors caught by the code
# itself are pretty-printed in French; everything else stays loud.

VERSION = "0.0.1"


def prompt_questions() -> int:
    """Print the menu and return the user's numeric choice (1-3).

    Loops until a valid digit in range is entered.
    """
    termcolor.cprint("Veuillez entrer le numéro correspondant :", "green")

    data_prompt = {
        1: "Programmer un nouveau post sur LinkedIn.",
        2: "Lancer en tâche de fond les posts programmés.",
        3: "Lancer un test de connexion.",
    }

    for i in data_prompt:
        print(f"- {i} : {data_prompt[i]}")

    while True:
        try:
            answer = int(input("\nVotre choix : "))
            if 1 <= answer <= len(data_prompt):
                return answer
            else:
                raise ValueError
        except ValueError:
            termcolor.cprint("Le chiffre doit être compris entre 1 et", "red", end="")
            termcolor.cprint(f" {len(data_prompt)}", "red")


def presentation() -> None:
    """Print the start-up banner."""
    border = "*" * 40
    print(termcolor.colored(border, "blue"))
    print(termcolor.colored("www.tansoftware.com", "blue"))
    print(termcolor.colored("automate linkedin posting", "blue"))
    print(termcolor.colored(f"version {VERSION}", "blue"))
    print(termcolor.colored(border, "blue"))


def questions() -> int:
    return prompt_questions()
