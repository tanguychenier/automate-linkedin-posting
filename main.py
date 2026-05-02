#!/usr/bin/env python
"""Entry point for the `automate-linkedin-posting` CLI.

Three actions are exposed via a numeric menu:

    1. Generate a new dated `.docx` draft in `scheduled_posts/`.
    2. Start the blocking background scheduler that publishes due drafts.
    3. Run a one-shot connectivity test against the LinkedIn UGC API.

The dispatch table below is intentionally explicit (no clever tricks) so a
beginner can read it linearly.
"""

from __future__ import annotations

import sys

from libs import generate_scheduled_post, post_on_linkedin, welcome


def main() -> int:
    welcome.presentation()
    try:
        result = welcome.questions()
    except (KeyboardInterrupt, EOFError):
        print("\nInterruption demandée. Bye.")
        return 130

    if result == 1:
        generate_scheduled_post.init()
    elif result == 2:
        post_on_linkedin.init()
    elif result == 3:
        post_on_linkedin.send_test()
    else:
        print("Mauvais choix, bye.")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
