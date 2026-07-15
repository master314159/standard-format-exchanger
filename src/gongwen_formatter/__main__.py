import sys


def main():
    if len(sys.argv) > 1:
        from .cli import run_cli

        raise SystemExit(run_cli(sys.argv[1:]))
    from .ui import run_gui

    run_gui()


if __name__ == "__main__":
    main()
