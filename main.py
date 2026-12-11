"""Rich interactive CLI for PPTX -> PDF conversion and Onyx File Connector upload."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

from rich import box
from rich.align import Align
from rich.console import Console
from rich.panel import Panel
from rich.progress import (
    BarColumn,
    Progress,
    SpinnerColumn,
    TaskProgressColumn,
    TextColumn,
    TimeElapsedColumn,
)
from rich.prompt import Confirm, Prompt
from rich.table import Table
from rich.text import Text

from pipeline import (
    ConversionResult,
    OnyxFileConnectorClient,
    PipelineConfig,
    PipelineError,
    UploadResult,
    convert_pptx_to_pdf,
    find_libreoffice,
    libreoffice_install_hint,
    list_converted_pdfs,
    list_done_pptx,
    list_pending_pptx,
    load_config,
    parse_index_selection,
    save_api_token_to_env,
    save_config,
)

console = Console()


def format_size(num_bytes: int | None) -> str:
    if num_bytes is None:
        return "-"
    size = float(num_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{size:.0f} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} GB"


def format_mtime(path: Path) -> str:
    return datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M")


def pause(message: str = "Enter를 누르면 메인 화면으로 돌아갑니다") -> None:
    console.print()
    Prompt.ask(f"[dim]{message}[/dim]", default="", show_default=False)


def render_file_table(
    title: str,
    files: list[Path],
    *,
    border_style: str = "cyan",
    uploaded_names: set[str] | None = None,
) -> Table:
    table = Table(
        title=title,
        box=box.ROUNDED,
        border_style=border_style,
        header_style="bold white",
        expand=True,
        show_lines=False,
    )
    table.add_column("번호", justify="right", style="bold cyan", width=6)
    table.add_column("파일명", style="white", overflow="fold")
    table.add_column("크기", justify="right", style="green", width=11)
    table.add_column("수정 일시", justify="center", style="dim", width=18)
    if uploaded_names is not None:
        table.add_column("Onyx 상태", justify="center", width=12)

    for idx, path in enumerate(files, start=1):
        row = [str(idx), path.name, format_size(path.stat().st_size), format_mtime(path)]
        if uploaded_names is not None:
            status = "[green]등록됨[/green]" if path.name in uploaded_names else "[yellow]미등록[/yellow]"
            row.append(status)
        table.add_row(*row)
    return table


def render_dashboard(config: PipelineConfig, client: OnyxFileConnectorClient) -> None:
    console.clear()
    pending_count = len(list_pending_pptx(config.inbox_dir))
    pdf_count = len(list_converted_pdfs(config.pdf_dir))
    done_count = len(list_done_pptx(config.done_dir))
    lo_path = find_libreoffice(config.libreoffice_path)

    title = Text()
    title.append("ONYX ", style="bold bright_cyan")
    title.append("PPTX → PDF & File Connector Pipeline", style="bold white")
    subtitle = Text("LibreOffice Headless 변환 · Onyx File Connector REST API 연동", style="dim")

    console.print(
        Panel(
            Align.center(Text.assemble(title, "\n", subtitle)),
            box=box.DOUBLE_EDGE,
            border_style="bright_cyan",
            padding=(0, 2),
        )
    )

    status = Table.grid(expand=True, padding=(0, 2))
    status.add_column(style="bold dim", width=16)
    status.add_column(ratio=1)
    status.add_row(
        "PPTX 대기 폴더",
        f"[bold yellow]{pending_count}개[/bold yellow]  [dim]{config.inbox_dir}[/dim]",
    )
    status.add_row(
        "PDF 저장 폴더",
        f"[bold green]{pdf_count}개[/bold green]  [dim]{config.pdf_dir}[/dim]",
    )
    status.add_row(
        "변환 완료 폴더",
        f"[bold cyan]{done_count}개[/bold cyan]  [dim]{config.done_dir}[/dim]",
    )
    status.add_row(
        "LibreOffice",
        f"[green]사용 가능[/green]  [dim]{lo_path}[/dim]"
        if lo_path
        else f"[bold red]미설치[/bold red]  [dim]{libreoffice_install_hint()}[/dim]",
    )
    auth_badge = f"[green]{client.auth_label}[/green]" if client.has_auth else "[yellow]미설정[/yellow]"
    status.add_row("Onyx 서버", f"{config.normalized_url}  (인증: {auth_badge})")
    conn_label = (
        f"[bold white]{config.connector_name}[/bold white] [dim](ID: {config.connector_id})[/dim]"
        if config.connector_id is not None
        else "[yellow]미선택 (업로드 시 선택/생성 가능)[/yellow]"
    )
    status.add_row("대상 커넥터", conn_label)

    console.print(Panel(status, title="[bold]현재 상태[/bold]", box=box.ROUNDED, border_style="blue"))

    menu = Table(box=box.SIMPLE_HEAVY, show_header=False, expand=True, padding=(0, 1))
    menu.add_column("번호", style="bold bright_cyan", width=5, justify="center")
    menu.add_column("메뉴", style="bold white", width=30)
    menu.add_column("설명", style="dim")

    menu.add_row("1", "PPTX 업로드 조회", "대기 폴더의 미변환 PPT/PPTX 목록 확인")
    menu.add_row("2", "PDF 변환", "대기 PPTX를 PDF로 변환 후 완료 폴더로 이동")
    menu.add_row("3", "PDF 변환 + Onyx 업로드", "변환부터 File Connector 업로드까지 한 번에 실행")
    menu.add_row("4", "변환된 PDF Onyx 업로드", "PDF 저장 폴더에서 파일을 골라 Onyx에 업로드")
    menu.add_row("5", "Onyx File Connector 관리", "커넥터 선택·생성, 등록 파일 및 인덱싱 상태 조회")
    menu.add_row("6", "설정", "Onyx URL, 인증(API Key/로그인), 폴더 경로 변경")
    menu.add_row("0", "종료", "프로그램 종료")

    console.print(Panel(menu, title="[bold]메뉴 선택[/bold]", box=box.ROUNDED, border_style="cyan"))


def prompt_select_files(files: list[Path], action_label: str) -> list[Path] | None:
    console.print(
        "[dim]번호 입력 예: [bold]all[/bold] (또는 Enter = 전체), "
        "[bold]1[/bold], [bold]1,3[/bold], [bold]1-3[/bold] / 취소: [bold]q[/bold][/dim]"
    )
    while True:
        raw = Prompt.ask(f"{action_label}할 파일 번호", default="all").strip()
        if raw.lower() in {"q", "quit", "취소"}:
            return None
        try:
            indices = parse_index_selection(raw, len(files), allow_all=True)
            return [files[i] for i in indices]
        except ValueError as exc:
            console.print(f"[red]{exc}[/red]")


def run_conversion(config: PipelineConfig, targets: list[Path]) -> list[ConversionResult]:
    results: list[ConversionResult] = []
    with Progress(
        SpinnerColumn(),
        TextColumn("[progress.description]{task.description}"),
        BarColumn(bar_width=32),
        TaskProgressColumn(),
        TimeElapsedColumn(),
        console=console,
    ) as progress:
        task_id = progress.add_task("PDF 변환 준비 중...", total=len(targets))
        for src in targets:
            progress.update(task_id, description=f"변환 중: [bold]{src.name}[/bold]")
            result = convert_pptx_to_pdf(
                src,
                config.pdf_dir,
                config.done_dir,
                libreoffice_path=config.libreoffice_path,
                timeout_sec=config.convert_timeout_sec,
            )
            results.append(result)
            progress.advance(task_id)

    summary = Table(title="PDF 변환 결과", box=box.ROUNDED, border_style="green", expand=True)
    summary.add_column("원본 파일", overflow="fold")
    summary.add_column("결과", justify="center", width=8)
    summary.add_column("저장된 PDF / 오류 내용", overflow="fold")
    summary.add_column("원본 이동 위치", overflow="fold", style="dim")

    ok_count = 0
    for res in results:
        if res.success and res.pdf_path and res.moved_source_path:
            ok_count += 1
            summary.add_row(
                res.source.name,
                "[bold green]성공[/bold green]",
                str(res.pdf_path),
                res.moved_source_path.name,
            )
        else:
            summary.add_row(
                res.source.name,
                "[bold red]실패[/bold red]",
                f"[red]{res.error}[/red]",
                "유지 (대기 폴더)",
            )
    console.print(summary)
    console.print(
        f"[bold]완료:[/bold] 성공 [green]{ok_count}건[/green] / "
        f"실패 [red]{len(results) - ok_count}건[/red]"
    )
    return results


def ensure_auth(config: PipelineConfig, client: OnyxFileConnectorClient) -> bool:
    if client.has_auth:
        return True
    console.print(
        Panel(
            "Onyx File Connector API 호출을 위해 인증이 필요합니다.\n"
            "• [bold]1[/bold]: 관리자 API Key 또는 PAT 입력 (Onyx UI → Admin / Profile에서 발급)\n"
            "• [bold]2[/bold]: Onyx 이메일 / 비밀번호 로그인 (현재 세션 메모리에만 유지)",
            title="[yellow]인증 필요[/yellow]",
            border_style="yellow",
            box=box.ROUNDED,
        )
    )
    mode = Prompt.ask("인증 방식 선택", choices=["1", "2", "0"], default="1")
    if mode == "0":
        return False
    if mode == "1":
        token = Prompt.ask("API Key 또는 PAT", password=True).strip()
        if not token:
            console.print("[red]토큰이 비어 있습니다.[/red]")
            return False
        config.api_token = token
        client.configure(config.normalized_url, token)
        if Confirm.ask("로컬 .env 파일에 토큰을 저장할까요?", default=True):
            save_api_token_to_env(token)
            console.print("[green].env에 저장했습니다.[/green]")
        return True

    email = Prompt.ask("Onyx 이메일").strip()
    password = Prompt.ask("비밀번호", password=True)
    with console.status("Onyx 로그인 중..."):
        client.login_basic(email, password)
    console.print(f"[green]{email} 계정으로 로그인했습니다.[/green]")
    return True


def choose_or_create_connector(
    config: PipelineConfig,
    client: OnyxFileConnectorClient,
    *,
    allow_create: bool = True,
) -> tuple[int | None, str] | None:
    """Return (connector_id, name); connector_id=None means create a new connector with `name`."""
    with console.status("Onyx File Connector 목록을 불러오는 중..."):
        connectors = client.list_file_connectors()

    if connectors:
        table = Table(title="Onyx File Connector 목록", box=box.ROUNDED, border_style="cyan", expand=True)
        table.add_column("번호", justify="right", style="bold cyan", width=6)
        table.add_column("ID", justify="right", width=6)
        table.add_column("커넥터 이름", style="bold white", overflow="fold")
        table.add_column("등록 파일 수", justify="right", style="green", width=12)
        for idx, conn in enumerate(connectors, start=1):
            locs = (conn.get("connector_specific_config") or {}).get("file_locations") or []
            marker = " [cyan](현재)[/cyan]" if conn.get("id") == config.connector_id else ""
            table.add_row(str(idx), str(conn["id"]), f"{conn['name']}{marker}", f"{len(locs)}개")
        console.print(table)
    else:
        console.print("[yellow]등록된 File Connector가 아직 없습니다.[/yellow]")

    hint = "번호 선택" + (" / 새 커넥터 생성: [bold]n[/bold]" if allow_create else "") + " / 취소: [bold]q[/bold]"
    console.print(f"[dim]{hint}[/dim]")
    default = "n" if (not connectors and allow_create) else "1"
    while True:
        raw = Prompt.ask("커넥터 선택", default=default).strip()
        if raw.lower() in {"q", "quit", "취소"}:
            return None
        if allow_create and raw.lower() in {"n", "new", "신규"}:
            name = Prompt.ask("새 File Connector 이름").strip()
            if not name:
                console.print("[red]이름을 입력해 주세요.[/red]")
                continue
            return (None, name)
        try:
            idx = parse_index_selection(raw, len(connectors), allow_all=False)[0]
            chosen = connectors[idx]
            return (int(chosen["id"]), str(chosen["name"]))
        except ValueError as exc:
            console.print(f"[red]{exc}[/red]")


def upload_pdfs_flow(
    config: PipelineConfig,
    client: OnyxFileConnectorClient,
    pdf_paths: list[Path],
) -> None:
    if not pdf_paths:
        console.print("[yellow]업로드할 PDF 파일이 없습니다.[/yellow]")
        return
    if not ensure_auth(config, client):
        return

    target_id = config.connector_id
    target_name = config.connector_name
    if target_id is not None:
        use_current = Confirm.ask(
            f"기본 커넥터 [bold]{target_name}[/bold] (ID: {target_id})에 업로드할까요?",
            default=True,
        )
        if not use_current:
            selection = choose_or_create_connector(config, client, allow_create=True)
            if selection is None:
                return
            target_id, target_name = selection
    else:
        selection = choose_or_create_connector(config, client, allow_create=True)
        if selection is None:
            return
        target_id, target_name = selection

    with console.status(f"PDF {len(pdf_paths)}개 업로드 및 인덱싱 요청 중..."):
        if target_id is None:
            res: UploadResult = client.create_file_connector(target_name, pdf_paths)
        else:
            res = client.upload_to_connector(
                target_id,
                target_name,
                pdf_paths,
                replace_existing=config.replace_existing,
            )

    if res.connector_id >= 0:
        config.connector_id = res.connector_id
        config.connector_name = res.connector_name
        save_config(config)

    lines = [
        f"커넥터: [bold white]{res.connector_name}[/bold white] (ID: {res.connector_id})"
        + (" [cyan]신규 생성[/cyan]" if res.created_connector else ""),
        f"업로드 파일 ({len(res.uploaded_files)}개): {', '.join(res.uploaded_files)}",
    ]
    if res.replaced_files:
        lines.append(f"교체된 기존 파일 ({len(res.replaced_files)}개): {', '.join(res.replaced_files)}")
    lines.append(f"커넥터 전체 파일 수: [bold green]{res.total_connector_files}개[/bold green]")
    lines.append("[dim]Onyx 백그라운드 인덱싱이 자동으로 트리거되었습니다. 메뉴 [5]에서 진행 상태를 확인할 수 있습니다.[/dim]")
    console.print(Panel("\n".join(lines), title="[bold green]업로드 완료[/bold green]", border_style="green"))


def handle_view_pending(config: PipelineConfig) -> None:
    console.clear()
    pending = list_pending_pptx(config.inbox_dir)
    done = list_done_pptx(config.done_dir)
    console.print(f"[dim]대기 폴더: {config.inbox_dir}[/dim]\n")
    if pending:
        console.print(render_file_table(f"변환 대기 PPTX 목록 ({len(pending)}개)", pending, border_style="yellow"))
    else:
        console.print(
            Panel(
                f"대기 중인 PPT/PPTX 파일이 없습니다.\n변환할 파일을 아래 폴더에 복사해 주세요:\n[bold]{config.inbox_dir}[/bold]",
                title="[yellow]PPTX 업로드 조회[/yellow]",
                border_style="yellow",
                box=box.ROUNDED,
            )
        )
    console.print(f"\n[dim]참고: 변환 완료 폴더({config.done_dir})에 {len(done)}개 보관 중[/dim]")
    pause()


def handle_convert(
    config: PipelineConfig,
    client: OnyxFileConnectorClient,
    *,
    auto_upload: bool = False,
) -> None:
    console.clear()
    pending = list_pending_pptx(config.inbox_dir)
    if not pending:
        console.print(
            Panel(
                f"변환할 PPT/PPTX 파일이 없습니다.\n파일을 먼저 넣어 주세요: [bold]{config.inbox_dir}[/bold]",
                title="[yellow]PDF 변환[/yellow]",
                border_style="yellow",
            )
        )
        pause()
        return

    if not find_libreoffice(config.libreoffice_path):
        console.print(
            Panel(
                "LibreOffice(soffice)를 찾을 수 없어 변환을 진행할 수 없습니다.\n"
                f"설치 명령: [bold cyan]{libreoffice_install_hint()}[/bold cyan]\n"
                "[dim]이미 설치되어 있다면 메뉴 [6] 설정에서 실행 파일 경로를 지정하세요.[/dim]",
                title="[bold red]LibreOffice 미설치[/bold red]",
                border_style="red",
            )
        )
        pause()
        return

    console.print(render_file_table(f"변환 대기 PPTX 목록 ({len(pending)}개)", pending, border_style="yellow"))
    targets = prompt_select_files(pending, "PDF로 변환")
    if not targets:
        return

    results = run_conversion(config, targets)
    converted_pdfs = [r.pdf_path for r in results if r.success and r.pdf_path]
    if converted_pdfs:
        should_upload = auto_upload or Confirm.ask(
            f"\n변환된 PDF {len(converted_pdfs)}개를 지금 Onyx File Connector에 업로드할까요?",
            default=False,
        )
        if should_upload:
            upload_pdfs_flow(config, client, converted_pdfs)
    pause()


def handle_upload_existing_pdfs(config: PipelineConfig, client: OnyxFileConnectorClient) -> None:
    console.clear()
    pdfs = list_converted_pdfs(config.pdf_dir)
    if not pdfs:
        console.print(
            Panel(
                f"PDF 저장 폴더에 파일이 없습니다: [bold]{config.pdf_dir}[/bold]",
                title="[yellow]변환된 PDF 업로드[/yellow]",
                border_style="yellow",
            )
        )
        pause()
        return

    uploaded_names: set[str] | None = None
    if client.has_auth and config.connector_id is not None:
        try:
            with console.status("선택된 커넥터 파일 목록 확인 중..."):
                remote = client.list_connector_files(config.connector_id)
                uploaded_names = {str(item.get("file_name")) for item in remote}
        except PipelineError:
            uploaded_names = None

    console.print(
        render_file_table(
            f"저장된 PDF 목록 ({len(pdfs)}개)",
            pdfs,
            border_style="green",
            uploaded_names=uploaded_names,
        )
    )
    targets = prompt_select_files(pdfs, "Onyx에 업로드")
    if not targets:
        return

    upload_pdfs_flow(config, client, targets)
    pause()


def _render_indexing_table(statuses: list[dict[str, Any]]) -> None:
    if not statuses:
        console.print("[yellow]조회된 File Connector 인덱싱 상태가 없습니다.[/yellow]")
        return
    table = Table(title="File Connector 인덱싱 상태", box=box.ROUNDED, border_style="magenta", expand=True)
    table.add_column("CC-Pair", justify="right", width=8)
    table.add_column("커넥터 이름", style="bold white", overflow="fold")
    table.add_column("진행 여부", justify="center", width=10)
    table.add_column("최근 상태", justify="center", width=16)
    table.add_column("색인 문서", justify="right", style="green", width=10)
    table.add_column("마지막 성공", justify="center", style="dim", width=20)

    for st in statuses:
        in_prog = "[yellow]진행 중[/yellow]" if st.get("in_progress") else "[dim]대기[/dim]"
        last = str(st.get("last_status") or st.get("last_finished_status") or "-")
        style = "green" if last.lower() == "success" else ("red" if "fail" in last.lower() else "cyan")
        last_ok = str(st.get("last_success") or "-")[:19].replace("T", " ")
        table.add_row(
            str(st.get("cc_pair_id", "-")),
            str(st.get("name", "-")),
            in_prog,
            f"[{style}]{last}[/{style}]",
            str(st.get("docs_indexed", 0)),
            last_ok,
        )
    console.print(table)


def handle_manage_connectors(config: PipelineConfig, client: OnyxFileConnectorClient) -> None:
    while True:
        console.clear()
        if not ensure_auth(config, client):
            return
        sub = Table(box=box.SIMPLE, show_header=False, expand=True)
        sub.add_column(style="bold cyan", width=4)
        sub.add_column(style="white")
        sub.add_row("1", "기본 File Connector 조회 및 선택")
        sub.add_row("2", "선택된 커넥터의 등록 파일 목록 보기")
        sub.add_row("3", "인덱싱 상태 조회")
        sub.add_row("4", "변환 완료(아카이브) PPTX 목록 보기")
        sub.add_row("0", "메인 화면으로 돌아가기")
        console.print(Panel(sub, title="[bold]Onyx File Connector 관리[/bold]", border_style="cyan"))

        choice = Prompt.ask("번호 선택", choices=["1", "2", "3", "4", "0"], default="0")
        if choice == "0":
            return
        try:
            if choice == "1":
                selection = choose_or_create_connector(config, client, allow_create=False)
                if selection is not None and selection[0] is not None:
                    config.connector_id, config.connector_name = selection
                    save_config(config)
                    console.print(
                        f"[green]기본 커넥터를 '{config.connector_name}' (ID: {config.connector_id})로 저장했습니다.[/green]"
                    )
            elif choice == "2":
                conn_id = config.connector_id
                conn_name = config.connector_name
                if conn_id is None:
                    selection = choose_or_create_connector(config, client, allow_create=False)
                    if selection is None or selection[0] is None:
                        continue
                    conn_id, conn_name = selection
                with console.status("등록된 파일 목록 조회 중..."):
                    files = client.list_connector_files(conn_id)
                table = Table(
                    title=f"{conn_name} (ID: {conn_id}) 등록 파일 ({len(files)}개)",
                    box=box.ROUNDED,
                    border_style="blue",
                    expand=True,
                )
                table.add_column("번호", justify="right", style="cyan", width=6)
                table.add_column("파일명", overflow="fold")
                table.add_column("크기", justify="right", style="green", width=11)
                table.add_column("업로드 일시", justify="center", style="dim", width=20)
                for idx, item in enumerate(files, start=1):
                    dt = str(item.get("upload_date") or "-")[:19].replace("T", " ")
                    table.add_row(str(idx), str(item.get("file_name", "-")), format_size(item.get("file_size")), dt)
                console.print(table)
            elif choice == "3":
                with console.status("인덱싱 상태 조회 중..."):
                    statuses = client.get_file_indexing_statuses()
                _render_indexing_table(statuses)
            elif choice == "4":
                done = list_done_pptx(config.done_dir)
                if done:
                    console.print(render_file_table(f"변환 완료 PPTX ({len(done)}개)", done, border_style="cyan"))
                else:
                    console.print("[yellow]변환 완료 폴더가 비어 있습니다.[/yellow]")
        except PipelineError as exc:
            console.print(f"[bold red]오류:[/bold red] {exc}")
        pause("Enter를 누르면 관리 메뉴로 돌아갑니다")


def handle_settings(config: PipelineConfig, client: OnyxFileConnectorClient) -> None:
    while True:
        console.clear()
        table = Table(box=box.SIMPLE, show_header=False, expand=True)
        table.add_column(style="bold cyan", width=4)
        table.add_column(style="bold white", width=24)
        table.add_column(style="dim", overflow="fold")
        table.add_row("1", "Onyx 서버 URL", config.normalized_url)
        table.add_row("2", "API Key / PAT 설정", "설정됨" if config.api_token else "미설정")
        table.add_row("3", "계정 로그인 (임시 세션)", client.logged_in_email or "미로그인")
        table.add_row("4", "PPTX 대기 폴더", str(config.inbox_dir))
        table.add_row("5", "PDF 저장 폴더", str(config.pdf_dir))
        table.add_row("6", "변환 완료 폴더", str(config.done_dir))
        table.add_row("7", "동일 파일명 교체 업로드", "예 (기존 파일 교체)" if config.replace_existing else "아니오 (중복 허용)")
        table.add_row("8", "LibreOffice 경로", config.libreoffice_path or "(자동 탐색)")
        table.add_row("0", "메인 화면으로 돌아가기", "")
        console.print(Panel(table, title="[bold]설정[/bold]", border_style="blue"))

        choice = Prompt.ask("변경할 항목", choices=[str(i) for i in range(9)], default="0")
        if choice == "0":
            return
        try:
            if choice == "1":
                url = Prompt.ask("Onyx 서버 URL", default=config.normalized_url).strip()
                if url:
                    config.onyx_url = url.rstrip("/")
                    client.configure(config.normalized_url, config.api_token)
                    save_config(config)
            elif choice == "2":
                token = Prompt.ask("API Key 또는 PAT (비우면 해제)", password=True).strip()
                config.api_token = token
                client.configure(config.normalized_url, token)
                if Confirm.ask("로컬 .env 파일에도 반영할까요?", default=True):
                    save_api_token_to_env(token)
            elif choice == "3":
                email = Prompt.ask("Onyx 이메일").strip()
                password = Prompt.ask("비밀번호", password=True)
                with console.status("로그인 중..."):
                    client.login_basic(email, password)
                console.print("[green]로그인 성공[/green]")
                pause("Enter를 누르세요")
            elif choice == "4":
                path = Prompt.ask("PPTX 대기 폴더 경로", default=str(config.inbox_dir)).strip()
                config.inbox_dir = Path(path).expanduser().resolve()
                config.ensure_dirs()
                save_config(config)
            elif choice == "5":
                path = Prompt.ask("PDF 저장 폴더 경로", default=str(config.pdf_dir)).strip()
                config.pdf_dir = Path(path).expanduser().resolve()
                config.ensure_dirs()
                save_config(config)
            elif choice == "6":
                path = Prompt.ask("변환 완료 폴더 경로", default=str(config.done_dir)).strip()
                config.done_dir = Path(path).expanduser().resolve()
                config.ensure_dirs()
                save_config(config)
            elif choice == "7":
                config.replace_existing = Confirm.ask("Onyx에 같은 이름의 PDF가 있으면 교체할까요?", default=config.replace_existing)
                save_config(config)
            elif choice == "8":
                lo = Prompt.ask("LibreOffice soffice 경로 (비우면 자동 탐색)", default=config.libreoffice_path).strip()
                config.libreoffice_path = lo
                save_config(config)
        except (PipelineError, OSError) as exc:
            console.print(f"[bold red]오류:[/bold red] {exc}")
            pause("Enter를 누르세요")


def main() -> None:
    config = load_config()
    config.ensure_dirs()
    client = OnyxFileConnectorClient(config.normalized_url, config.api_token)

    while True:
        render_dashboard(config, client)
        try:
            choice = Prompt.ask(
                "[bold cyan]번호 선택[/bold cyan]",
                choices=["1", "2", "3", "4", "5", "6", "0"],
                default="1",
            )
            if choice == "0":
                console.print("[dim]종료합니다.[/dim]")
                break
            if choice == "1":
                handle_view_pending(config)
            elif choice == "2":
                handle_convert(config, client, auto_upload=False)
            elif choice == "3":
                handle_convert(config, client, auto_upload=True)
            elif choice == "4":
                handle_upload_existing_pdfs(config, client)
            elif choice == "5":
                handle_manage_connectors(config, client)
            elif choice == "6":
                handle_settings(config, client)
        except KeyboardInterrupt:
            console.print("\n[yellow]작업을 취소하고 메인 화면으로 돌아갑니다.[/yellow]")
            pause()
        except PipelineError as exc:
            console.print(f"\n[bold red]오류:[/bold red] {exc}")
            pause()


if __name__ == "__main__":
    main()
