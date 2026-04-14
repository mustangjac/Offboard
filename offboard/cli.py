"""
CLI entry point for the M365 Offboarding Tool.

Usage examples
--------------
# Interactive (device code login, prompts for user):
  offboard --auth device

# Unattended (service principal, skip confirmation):
  offboard --auth client --user jsmith@contoso.com --yes

# Skip specific tasks:
  offboard -u jsmith@contoso.com --skip-licenses --skip-ooo

# Dry run (preview tasks without executing):
  offboard -u jsmith@contoso.com --dry-run

# Save a report:
  offboard -u jsmith@contoso.com --report
"""

import datetime
import os
import sys
from pathlib import Path
from typing import Optional

import click
from rich.console import Console
from rich.panel import Panel
from rich.prompt import Confirm, Prompt
from rich.table import Table
from rich.text import Text

from . import __version__
from .auth import get_token_client_credentials, get_token_device_code
from .graph_client import GraphClient, GraphError
from . import tasks as task_module

console = Console()
err_console = Console(stderr=True)


# ---------------------------------------------------------------------------
# Display helpers
# ---------------------------------------------------------------------------

def _user_table(user: dict) -> Table:
    table = Table(title="User Account", show_header=False, border_style="blue")
    table.add_column("Field", style="cyan", no_wrap=True)
    table.add_column("Value")

    fields = [
        ("Display Name", user.get("displayName")),
        ("UPN", user.get("userPrincipalName")),
        ("Email", user.get("mail")),
        ("Job Title", user.get("jobTitle")),
        ("Department", user.get("department")),
        ("Office", user.get("officeLocation")),
        (
            "Account Status",
            "[green]Enabled[/green]" if user.get("accountEnabled") else "[red]Disabled[/red]",
        ),
    ]
    for label, value in fields:
        if value:
            table.add_row(label, value)
    return table


def _results_table(results: list[dict]) -> Table:
    table = Table(title="Offboarding Summary", border_style="blue")
    table.add_column("Task", style="cyan")
    table.add_column("Status", justify="center")
    table.add_column("Details")

    for r in results:
        if r["success"]:
            status = Text("PASS", style="bold green")
        else:
            status = Text("FAIL", style="bold red")
        msg = r["message"]
        # Long messages (e.g. PowerShell instructions) are truncated in the table;
        # they are displayed in full in a dedicated panel below.
        if len(msg) > 72:
            msg = msg[:69] + "..."
        table.add_row(r["task"], status, msg)
    return table


def _powershell_panels(results: list[dict]) -> None:
    """Print a panel for every failed task that carries PowerShell fallback commands."""
    for r in results:
        if r["success"]:
            continue
        details = r.get("details") or {}
        ps_cmds: list[str] = details.get("powershell_commands", [])
        if not ps_cmds:
            continue
        manager_info = ""
        if details.get("manager_upn"):
            manager_info = f"Manager: [cyan]{details['manager']}[/cyan] ({details['manager_upn']})\n\n"
        cmd_text = "\n".join(ps_cmds)
        console.print(
            Panel(
                f"{manager_info}[bold]Exchange Online PowerShell commands:[/bold]\n\n"
                f"[yellow]{cmd_text}[/yellow]",
                title=f"[bold red]Manual step required — {r['task']}[/bold red]",
                border_style="red",
            )
        )


def _build_report(user: dict, results: list[dict]) -> str:
    timestamp = datetime.datetime.now().isoformat(timespec="seconds")
    lines = [
        "=" * 60,
        "M365 Offboarding Report",
        f"Generated : {timestamp}",
        "=" * 60,
        "",
        "User",
        f"  Display Name : {user.get('displayName')}",
        f"  UPN          : {user.get('userPrincipalName')}",
        f"  Object ID    : {user.get('id')}",
        "",
        "Tasks",
    ]
    for r in results:
        status = "OK  " if r["success"] else "FAIL"
        lines.append(f"  [{status}] {r['task']}: {r['message']}")

    # Generated password — shown separately so it's easy to find.
    for r in results:
        if r["task"] == "Reset Password" and r["success"] and r.get("details"):
            lines += [
                "",
                "Generated Password (store securely!)",
                f"  {r['details']['password']}",
            ]

    # PowerShell fallback commands for any tasks that couldn't use Graph API.
    ps_sections: list[list[str]] = []
    for r in results:
        cmds: list[str] = (r.get("details") or {}).get("powershell_commands", [])
        if cmds:
            ps_sections.append([f"  Task: {r['task']}"] + [f"    {c}" for c in cmds])

    if ps_sections:
        lines += ["", "Manual Steps (Exchange Online PowerShell)"]
        for section in ps_sections:
            lines += section
            lines.append("")

    lines += ["=" * 60]
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# CLI command
# ---------------------------------------------------------------------------

@click.command(context_settings={"help_option_names": ["-h", "--help"]})
@click.version_option(__version__, "-V", "--version")
@click.option("--user", "-u", metavar="UPN_OR_EMAIL", help="Target user UPN or email address.")
@click.option(
    "--auth", "-a",
    type=click.Choice(["client", "device"], case_sensitive=False),
    default="client",
    show_default=True,
    help=(
        "Authentication method.  'client' uses a service principal "
        "(requires AZURE_CLIENT_SECRET).  'device' opens a browser sign-in."
    ),
)
@click.option("--ooo-message", metavar="TEXT", help="Custom out-of-office reply text.")
@click.option("--job-title", metavar="TEXT", help="Overwrite job title (e.g. 'Former Employee').")
@click.option("--department", metavar="TEXT", help="Overwrite department field.")
@click.option("--skip-rename", is_flag=True, help="Skip prepending 'zzInactive - ' to display name.")
@click.option("--skip-groups", is_flag=True, help="Skip removing from groups.")
@click.option("--skip-licenses", is_flag=True, help="Skip removing licenses.")
@click.option("--skip-mfa", is_flag=True, help="Skip removing MFA methods.")
@click.option("--skip-ooo", is_flag=True, help="Skip setting out-of-office reply.")
@click.option("--skip-hide-gal", is_flag=True, help="Skip hiding user from GAL.")
@click.option("--skip-manager", is_flag=True, help="Skip removing the directory manager relationship.")
@click.option("--skip-convert-mailbox", is_flag=True, help="Skip converting mailbox to shared.")
@click.option("--skip-manager-perms", is_flag=True, help="Skip granting manager Full Access + Send As.")
@click.option("--dry-run", is_flag=True, help="Show what would be done without making changes.")
@click.option("--yes", "-y", is_flag=True, help="Skip all confirmation prompts.")
@click.option("--report", is_flag=True, help="Save a text report file after completion.")
@click.option("--report-path", metavar="PATH", help="Path for the report file (implies --report).")
def main(
    user: Optional[str],
    auth: str,
    ooo_message: Optional[str],
    job_title: Optional[str],
    department: Optional[str],
    skip_rename: bool,
    skip_groups: bool,
    skip_licenses: bool,
    skip_mfa: bool,
    skip_ooo: bool,
    skip_hide_gal: bool,
    skip_manager: bool,
    skip_convert_mailbox: bool,
    skip_manager_perms: bool,
    dry_run: bool,
    yes: bool,
    report: bool,
    report_path: Optional[str],
):
    """Microsoft 365 user offboarding tool for IT administrators.

    Performs a configurable set of offboarding actions against a Microsoft 365
    account via the Microsoft Graph API.  Credentials are read from environment
    variables (copy .env.example to .env).

    Required Azure AD app permissions (application or delegated):\n
      User.ReadWrite.All, Group.ReadWrite.All, Directory.ReadWrite.All,\n
      MailboxSettings.ReadWrite, UserAuthenticationMethod.ReadWrite.All\n
\n
    Note: mailbox conversion and Full Access / Send As permissions use the\n
    Graph API beta endpoint.  If those calls are unavailable in your tenant,\n
    the tool will print the equivalent Exchange Online PowerShell commands.
    """
    console.print(
        Panel.fit(
            f"[bold blue]M365 Offboarding Tool[/bold blue]  v{__version__}",
            border_style="blue",
        )
    )

    if dry_run:
        console.print("[yellow]DRY RUN mode — no changes will be made.[/yellow]\n")

    # ------------------------------------------------------------------
    # Authenticate
    # ------------------------------------------------------------------
    with console.status("Authenticating with Microsoft Graph..."):
        try:
            if auth == "client":
                token = get_token_client_credentials()
            else:
                # Device code: we pause the spinner to print the prompt.
                console.print()
                token = get_token_device_code(
                    status_callback=lambda msg: console.print(f"\n[bold]{msg}[/bold]\n")
                )
            client = GraphClient(token)
        except Exception as exc:
            err_console.print(f"[red]Authentication failed:[/red] {exc}")
            sys.exit(1)

    console.print("[green]Authenticated successfully.[/green]\n")

    # ------------------------------------------------------------------
    # Look up target user
    # ------------------------------------------------------------------
    if not user:
        user = Prompt.ask("[bold]Enter user UPN or email address[/bold]")

    with console.status(f"Looking up user: [cyan]{user}[/cyan]..."):
        try:
            user_data = client.get(
                f"/users/{user}",
                params={
                    "$select": (
                        "id,displayName,userPrincipalName,mail,"
                        "jobTitle,department,officeLocation,accountEnabled"
                    )
                },
            )
        except GraphError as exc:
            if exc.status_code == 404:
                err_console.print(f"[red]User not found:[/red] {user}")
            else:
                err_console.print(f"[red]Error looking up user:[/red] {exc}")
            sys.exit(1)
        except Exception as exc:
            err_console.print(f"[red]Unexpected error:[/red] {exc}")
            sys.exit(1)

    console.print(_user_table(user_data))
    console.print()

    # ------------------------------------------------------------------
    # Confirm
    # ------------------------------------------------------------------
    if not yes and not dry_run:
        confirmed = Confirm.ask(
            f"[bold yellow]Proceed with offboarding "
            f"[cyan]{user_data['displayName']}[/cyan]?[/bold yellow]"
        )
        if not confirmed:
            console.print("Aborted.")
            sys.exit(0)

    # ------------------------------------------------------------------
    # Dry run: just list tasks and exit
    # ------------------------------------------------------------------
    if dry_run:
        _print_planned_tasks(
            skip_rename=skip_rename,
            skip_groups=skip_groups,
            skip_licenses=skip_licenses,
            skip_mfa=skip_mfa,
            skip_ooo=skip_ooo,
            skip_hide_gal=skip_hide_gal,
            skip_manager=skip_manager,
            skip_convert_mailbox=skip_convert_mailbox,
            skip_manager_perms=skip_manager_perms,
            job_title=job_title,
            department=department,
        )
        console.print("\n[yellow]Dry run complete — no changes were made.[/yellow]")
        sys.exit(0)

    # ------------------------------------------------------------------
    # Execute offboarding tasks
    # ------------------------------------------------------------------
    user_id = user_data["id"]
    results: list[dict] = []

    def _on_progress(task_name: str) -> None:
        console.print(f"  Running: [cyan]{task_name}[/cyan]...")

    console.print("[bold]Running offboarding tasks...[/bold]")
    results = task_module.run_offboarding(
        client,
        user_id,
        user_upn=user_data.get("userPrincipalName", ""),
        ooo_message=ooo_message,
        skip_rename=skip_rename,
        skip_groups=skip_groups,
        skip_licenses=skip_licenses,
        skip_mfa=skip_mfa,
        skip_ooo=skip_ooo,
        skip_hide_gal=skip_hide_gal,
        skip_manager=skip_manager,
        skip_convert_mailbox=skip_convert_mailbox,
        skip_manager_perms=skip_manager_perms,
        job_title=job_title,
        department=department,
        progress_callback=_on_progress,
    )

    console.print()

    # ------------------------------------------------------------------
    # Show results table
    # ------------------------------------------------------------------
    console.print(_results_table(results))

    success_count = sum(1 for r in results if r["success"])
    fail_count = len(results) - success_count

    if fail_count == 0:
        console.print(
            f"\n[bold green]All {success_count} tasks completed successfully.[/bold green]"
        )
    else:
        console.print(
            f"\n[bold yellow]{success_count}/{len(results)} tasks succeeded, "
            f"{fail_count} failed.[/bold yellow]"
        )

    # ------------------------------------------------------------------
    # PowerShell fallback panels (for Exchange ACL tasks)
    # ------------------------------------------------------------------
    _powershell_panels(results)

    # ------------------------------------------------------------------
    # Show generated password
    # ------------------------------------------------------------------
    for r in results:
        if r["task"] == "Reset Password" and r["success"] and r.get("details"):
            console.print(
                Panel(
                    f"[bold]New password:[/bold] {r['details']['password']}\n\n"
                    "[yellow]Store this password securely. "
                    "It will not be displayed again.[/yellow]",
                    title="[bold]Generated Password[/bold]",
                    border_style="yellow",
                )
            )
            break

    # ------------------------------------------------------------------
    # Save report
    # ------------------------------------------------------------------
    if report or report_path:
        report_text = _build_report(user_data, results)
        if report_path:
            path = Path(report_path)
        else:
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            upn_safe = user_data.get("userPrincipalName", "unknown").split("@")[0]
            path = Path(f"offboard_report_{upn_safe}_{ts}.txt")
        path.write_text(report_text, encoding="utf-8")
        console.print(f"\n[green]Report saved:[/green] {path.resolve()}")


def _print_planned_tasks(
    *,
    skip_rename: bool,
    skip_groups: bool,
    skip_licenses: bool,
    skip_mfa: bool,
    skip_ooo: bool,
    skip_hide_gal: bool,
    skip_manager: bool,
    skip_convert_mailbox: bool,
    skip_manager_perms: bool,
    job_title: Optional[str],
    department: Optional[str],
) -> None:
    """Print a preview of tasks that would be executed."""
    table = Table(title="Planned Tasks (dry run)", border_style="yellow")
    table.add_column("#", justify="right", style="dim")
    table.add_column("Task")
    table.add_column("Will Run?", justify="center")
    table.add_column("Note", style="dim")

    planned = [
        ("Block Sign-In",              True,                             ""),
        ("Reset Password",             True,                             ""),
        ("Revoke Sessions",            True,                             ""),
        ("Rename (zzInactive prefix)", not skip_rename,                  ""),
        ("Hide from GAL",              not skip_hide_gal,                ""),
        ("Remove Manager",             not skip_manager,                 "directory relationship"),
        ("Remove from Groups",         not skip_groups,                  ""),
        ("Convert to Shared Mailbox",  not skip_convert_mailbox,         "Graph beta"),
        ("Grant Manager Mailbox Access", not skip_manager_perms,         "Graph beta / PowerShell fallback"),
        ("Remove Licenses",            not skip_licenses,                ""),
        ("Remove MFA Methods",         not skip_mfa,                     ""),
        ("Set Out-of-Office",          not skip_ooo,                     ""),
        ("Update Attributes",          job_title is not None or department is not None, "optional"),
    ]

    for idx, (name, will_run, note) in enumerate(planned, 1):
        status = "[green]Yes[/green]" if will_run else "[dim]No (skipped)[/dim]"
        table.add_row(str(idx), name, status, note)

    console.print(table)
