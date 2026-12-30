"""Terminal setup, diagnostics, direct mail commands and Codex registration."""

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

from . import outlook, profile
from .mail import MailError, Outgoing
from .outlook import Mailbox


def register():
    codex = shutil.which("codex")
    if not codex:
        print("Codex CLI not found. Add this section to your Codex config.toml:")
        print("[mcp_servers.email-agent]")
        print("command = " + json.dumps(sys.executable, ensure_ascii=False))
        print('args = ["-I", "-m", "email_agent", "serve"]')
        print("tool_timeout_sec = 180")
        return
    # Keep the venv path, even if python is a symlink. No secrets in Codex config.
    args = [
        codex,
        "mcp",
        "add",
        "email-agent",
        "--",
        sys.executable,
        "-I",
        "-m",
        "email_agent",
        "serve",
    ]
    if subprocess.run(args, check=False).returncode:
        raise MailError("Could not register email-agent. Check codex mcp list.")
    print("Restart Codex and ask it to run email-agent connection_status.")


def setup(args):
    choices = outlook.accounts()
    if not choices:
        raise MailError(
            "No POP3 account with a delivery store found. Check the open Outlook profile."
        )
    for i, item in enumerate(choices, 1):
        print(f"{i}. {item.account}")
    if args.account:
        selected = [c for c in choices if c.account.casefold() == args.account.casefold()]
        if len(selected) != 1:
            raise MailError("Specify a single listed POP3 account.")
        chosen = selected[0]
    else:
        number = input("Choose your POP3 account number: ").strip()
        if not number.isdecimal() or not 1 <= int(number) <= len(choices):
            raise MailError("Enter a listed number.")
        chosen = choices[int(number) - 1]
    chosen = chosen.model_copy(update={"enable_send": args.enable_send})
    print("Checking the Inbox without using your current selection…", flush=True)

    def inspect(app):
        mailbox = Mailbox(app, chosen)
        return {**mailbox.check(), **mailbox.probe()}

    report = outlook.on_desktop(inspect)
    print(json.dumps(report, indent=2))
    if report["body_access"] != "text":
        print("No usable body returned. Try probe with a known ordinary message ID.")
    chosen.save()
    if args.register:
        register()


def parser():
    cli = argparse.ArgumentParser(prog="email-agent", description="Outlook mail for Codex")
    commands = cli.add_subparsers(dest="command", required=True)
    signin = commands.add_parser("setup", help="Choose a POP3 account and test Outlook COM")
    signin.add_argument("--account", help="Choose the POP3 account by SMTP address")
    signin.add_argument("--enable-send", action="store_true", help="Enable reviewed sends")
    signin.add_argument("--register", action="store_true", help="Add the MCP server to Codex")
    commands.add_parser("register", help="Register this installation in Codex")
    commands.add_parser("serve", help="Start the local stdio MCP server")
    commands.add_parser("disconnect", help="Forget the local account selection")
    commands.add_parser("status", help="Check the selected account and store")
    commands.add_parser("folders", help="List mail folders in the selected store")
    probe = commands.add_parser("probe", help="Check body access without printing content")
    probe.add_argument("message_id", nargs="?", help="Defaults to newest Inbox email")
    inbox = commands.add_parser("list", help="List message headers")
    inbox.add_argument("--folder", help="inbox, sentitems or folder ID", default="inbox")
    inbox.add_argument("--unread", action="store_true")
    inbox.add_argument("--limit", type=int, default=10)
    inbox.add_argument("--offset", type=int, default=0)
    search = commands.add_parser("search", help="Search across folders")
    search.add_argument("query")
    search.add_argument("--limit", type=int, default=10)
    read = commands.add_parser("read", help="Read a plain-text message by ID")
    read.add_argument("message_id")
    read.add_argument("--offset", type=int, default=0)
    files = commands.add_parser("attachments", help="List attachments on a message")
    files.add_argument("message_id")
    summaries = commands.add_parser("summarize-attachments", help="Summarize files on a message")
    summaries.add_argument("message_id")
    summaries.add_argument("--offset", type=int, default=0)
    summaries.add_argument("--markdown", action="store_true", help="Print local Markdown summaries")
    for name, help_text in [
        ("read-attachment", "Extract a page of attachment text or rows"),
        ("summarize-attachment", "Summarize a file locally"),
    ]:
        command = commands.add_parser(name, help=help_text)
        command.add_argument("message_id")
        command.add_argument("index", type=int, help="One-based attachment index")
        if name == "read-attachment":
            command.add_argument("--offset", type=int, default=0)
    send = commands.add_parser("send", help="Review and send an email interactively")
    send.add_argument(
        "--to", action="append", required=True, help="One address, repeat for multiple"
    )
    send.add_argument("--subject", required=True)
    send.add_argument("--body-file", type=Path, required=True, help="Plain-text UTF-8 file")
    return cli


def run(args):
    match args.command:
        case "setup":
            setup(args)
        case "register":
            register()
        case "serve":
            from .server import create_server

            create_server().run(transport="stdio")
        case "disconnect":
            profile.PATH.unlink(missing_ok=True)
            print("Account selection removed. Outlook is unchanged.")
        case "status":
            return outlook.call(Mailbox.check)
        case "probe":
            return outlook.call(Mailbox.probe, args.message_id)
        case "folders":
            return outlook.call(Mailbox.list_folders)
        case "list":
            return outlook.call(
                Mailbox.list_messages, args.folder, args.limit, args.offset, args.unread
            )
        case "search":
            return outlook.call(Mailbox.search, args.query, args.limit)
        case "read":
            return outlook.call(Mailbox.read, args.message_id, args.offset)
        case "attachments":
            return outlook.call(Mailbox.list_attachments, args.message_id)
        case "summarize-attachments":
            result = outlook.summarize_attachments(args.message_id, args.offset)
            if args.markdown:
                from .markdown import render_summaries

                print(render_summaries(result), end="")
                return
            return result
        case "read-attachment":
            return outlook.attachment_content(args.message_id, args.index, args.offset)
        case "summarize-attachment":
            return outlook.attachment_content(args.message_id, args.index)
        case "send":
            if not sys.stdin.isatty() or not sys.stdout.isatty():
                raise MailError("Sending requires interactive terminal review.")
            mailbox = profile.load()
            mailbox.require_send()
            mail = Outgoing.prepare(
                args.to, args.subject, args.body_file.read_text(encoding="utf-8")
            )
            print(mail.preview(mailbox.account))
            if input("Type SEND to submit this email: ") != "SEND":
                return {"status": "cancelled", "sent": False}
            return outlook.call(Mailbox.send, mail, expected=mailbox)


def main():
    try:
        result = run(parser().parse_args())
        if result is not None:
            print(json.dumps(result, indent=2))
    except (EOFError, KeyboardInterrupt):
        print("Interrupted. If submitting mail, check Sent Items before retrying.", file=sys.stderr)
        return 130
    except (MailError, OSError, UnicodeError) as error:
        print(f"email-agent: {error}", file=sys.stderr)
        return 1
    return 0
