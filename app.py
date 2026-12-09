"""
Unified entry point for CID Automation executable.

Exposes every tool in this folder from a single executable:
  1. Create / Update CIDs       (main.py)
  2. Update Accreditation Logo  (logo_update.py)
  3. Sunset / Unlive CIDs       (sunsettled.py)
  4. Check CID (Read-only)      (check_cid.py)
  5. Inspect Skills Page        (inspect_skills.py)

Supports both interactive menu mode (double-click / no arguments) and
direct CLI subcommands:
  CID_Automation.exe main
  CID_Automation.exe logo
  CID_Automation.exe sunset
  CID_Automation.exe check <courseId> [<courseId> ...]
  CID_Automation.exe inspect
"""

import sys

import main as cid_main
import logo_update
import sunsettled
import check_cid
import inspect_skills


USAGE_TEXT = """CID Automation - Unified Tool

Usage:
  CID_Automation.exe                 Open interactive menu
  CID_Automation.exe main            Create / Update CIDs (Single or Batch Excel)
  CID_Automation.exe logo            Add Simplilearn_New accreditation logo
  CID_Automation.exe sunset          Sunset (unlive) CIDs on SkillUp
  CID_Automation.exe check <id...>   Read-only check for one or more CIDs
  CID_Automation.exe inspect         Inspect Additional Content page (CID 8007)
  CID_Automation.exe --help          Show this help message
"""


def run_interactive():
    print("\n==================================================")
    print("CID AUTOMATION SUITE")
    print("==================================================")
    print("1. Create / Update CIDs (Single or Batch Excel)")
    print("2. Update Accreditation Logo (Simplilearn_New)")
    print("3. Sunset / Unlive CIDs")
    print("4. Check CID (Read-only)")
    print("5. Inspect Skills Page")
    print("0. Exit")

    choice = input("\nSelect an option (0-5): ").strip()

    if choice == "0":
        return
    if choice == "1":
        cid_main.main()
    elif choice == "2":
        logo_update.main()
    elif choice == "3":
        sunsettled.main()
    elif choice == "4":
        check_cid.main()
    elif choice == "5":
        inspect_skills.main()
    else:
        raise Exception("Invalid selection. Enter a number from 0 to 5.")


def dispatch_cli(args):
    cmd = args[0].lower()

    if cmd in ("-h", "--help", "help"):
        print(USAGE_TEXT)
        return
    if cmd == "main":
        cid_main.main()
    elif cmd == "logo":
        logo_update.main()
    elif cmd == "sunset":
        sunsettled.main()
    elif cmd == "check":
        check_cid.main(args[1:])
    elif cmd == "inspect":
        inspect_skills.main()
    else:
        print(f"Unknown command: {args[0]}\n")
        print(USAGE_TEXT)
        sys.exit(1)


if __name__ == "__main__":
    try:
        if len(sys.argv) > 1:
            dispatch_cli(sys.argv[1:])
        else:
            run_interactive()
    except (KeyboardInterrupt, EOFError):
        print("\nCancelled.")
    except Exception as error:
        print("\n==================================================")
        print("AUTOMATION STOPPED")
        print("==================================================")
        print("\nERROR:")
        print(error)
        print("\n==================================================")
        logo_update.pause_for_enter()
