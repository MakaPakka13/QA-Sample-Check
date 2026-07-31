import sys

from qa_scanner.ui import launch_app


def _run_scanner_helper_from_cli() -> bool:
    """Run scanner helper mode when app is started with helper arguments."""
    if len(sys.argv) == 3 and sys.argv[1] == "--scanner-helper":
        from qa_scanner.scanner_helper import run

        run(int(sys.argv[2]))
        return True
    return False


if __name__ == "__main__":
    if not _run_scanner_helper_from_cli():
        launch_app()
