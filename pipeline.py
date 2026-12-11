"""Cross-platform PPTX -> PDF conversion (LibreOffice) and Onyx File Connector API client."""

from __future__ import annotations

import json
import os
import platform
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

import requests

BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / ".onyx_pipeline.json"
ENV_FILE = BASE_DIR / ".env"
PPT_EXTENSIONS = {".pptx", ".ppt"}


class PipelineError(Exception):
    """Domain error with a user-facing message."""


@dataclass
class PipelineConfig:
    onyx_url: str = "http://localhost:3000"
    inbox_dir: Path = field(default_factory=lambda: BASE_DIR / "pptx_inbox")
    pdf_dir: Path = field(default_factory=lambda: BASE_DIR / "pdf_output")
    done_dir: Path = field(default_factory=lambda: BASE_DIR / "pptx_done")
    connector_id: int | None = None
    connector_name: str = ""
    replace_existing: bool = True
    libreoffice_path: str = ""
    convert_timeout_sec: int = 300
    api_token: str = ""

    def ensure_dirs(self) -> None:
        self.inbox_dir.mkdir(parents=True, exist_ok=True)
        self.pdf_dir.mkdir(parents=True, exist_ok=True)
        self.done_dir.mkdir(parents=True, exist_ok=True)

    @property
    def normalized_url(self) -> str:
        return self.onyx_url.strip().rstrip("/")


@dataclass
class ConversionResult:
    source: Path
    success: bool
    pdf_path: Path | None = None
    moved_source_path: Path | None = None
    error: str = ""


@dataclass
class UploadResult:
    connector_id: int
    connector_name: str
    uploaded_files: list[str]
    replaced_files: list[str]
    created_connector: bool = False
    total_connector_files: int = 0


def _read_dotenv(path: Path) -> dict[str, str]:
    values: dict[str, str] = {}
    if not path.is_file():
        return values
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in {"'", '"'}:
            value = value[1:-1]
        values[key] = value
    return values


def save_api_token_to_env(token: str, env_path: Path = ENV_FILE) -> None:
    """Persist ONYX_API_KEY in local .env with owner-only permissions on POSIX."""
    lines: list[str] = []
    replaced = False
    if env_path.is_file():
        for raw_line in env_path.read_text(encoding="utf-8").splitlines():
            if raw_line.strip().startswith("ONYX_API_KEY="):
                if token:
                    lines.append(f'ONYX_API_KEY="{token}"')
                replaced = True
            else:
                lines.append(raw_line)
    if not replaced and token:
        lines.append(f'ONYX_API_KEY="{token}"')
    content = "\n".join(lines).rstrip() + ("\n" if lines else "")
    env_path.write_text(content, encoding="utf-8")
    if os.name == "posix":
        os.chmod(env_path, 0o600)


def _resolve_dir(value: str | None, default: Path) -> Path:
    if not value:
        return default
    p = Path(value).expanduser()
    return p if p.is_absolute() else (BASE_DIR / p).resolve()


def load_config(config_path: Path = CONFIG_FILE, env_path: Path = ENV_FILE) -> PipelineConfig:
    data: dict[str, Any] = {}
    if config_path.is_file():
        try:
            data = json.loads(config_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            data = {}

    dotenv = _read_dotenv(env_path)
    token = (
        os.environ.get("ONYX_API_KEY")
        or os.environ.get("ONYX_PAT")
        or dotenv.get("ONYX_API_KEY")
        or dotenv.get("ONYX_PAT")
        or ""
    ).strip()

    raw_conn_id = data.get("connector_id")
    connector_id = int(raw_conn_id) if isinstance(raw_conn_id, int) else None

    return PipelineConfig(
        onyx_url=str(data.get("onyx_url") or os.environ.get("ONYX_URL") or "http://localhost:3000"),
        inbox_dir=_resolve_dir(data.get("inbox_dir"), BASE_DIR / "pptx_inbox"),
        pdf_dir=_resolve_dir(data.get("pdf_dir"), BASE_DIR / "pdf_output"),
        done_dir=_resolve_dir(data.get("done_dir"), BASE_DIR / "pptx_done"),
        connector_id=connector_id,
        connector_name=str(data.get("connector_name") or ""),
        replace_existing=bool(data.get("replace_existing", True)),
        libreoffice_path=str(data.get("libreoffice_path") or ""),
        convert_timeout_sec=int(data.get("convert_timeout_sec") or 300),
        api_token=token,
    )


def save_config(config: PipelineConfig, config_path: Path = CONFIG_FILE) -> None:
    """Save non-secret pipeline preferences to JSON."""
    payload = {
        "onyx_url": config.normalized_url,
        "inbox_dir": str(config.inbox_dir),
        "pdf_dir": str(config.pdf_dir),
        "done_dir": str(config.done_dir),
        "connector_id": config.connector_id,
        "connector_name": config.connector_name,
        "replace_existing": config.replace_existing,
        "libreoffice_path": config.libreoffice_path,
        "convert_timeout_sec": config.convert_timeout_sec,
    }
    config_path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def list_pending_pptx(inbox_dir: Path) -> list[Path]:
    if not inbox_dir.is_dir():
        return []
    files = [
        p
        for p in inbox_dir.iterdir()
        if p.is_file()
        and p.suffix.lower() in PPT_EXTENSIONS
        and not p.name.startswith("~$")
        and not p.name.startswith(".")
    ]
    return sorted(files, key=lambda p: p.name.lower())


def list_converted_pdfs(pdf_dir: Path) -> list[Path]:
    if not pdf_dir.is_dir():
        return []
    files = [
        p
        for p in pdf_dir.iterdir()
        if p.is_file() and p.suffix.lower() == ".pdf" and not p.name.startswith(".")
    ]
    return sorted(files, key=lambda p: p.name.lower())


def list_done_pptx(done_dir: Path) -> list[Path]:
    if not done_dir.is_dir():
        return []
    files = [
        p
        for p in done_dir.iterdir()
        if p.is_file() and p.suffix.lower() in PPT_EXTENSIONS and not p.name.startswith(".")
    ]
    return sorted(files, key=lambda p: p.stat().st_mtime, reverse=True)


def parse_index_selection(raw: str, max_index: int, *, allow_all: bool = True) -> list[int]:
    """Parse 1-based input like 'all', '2', '1,3', '1-4' into ordered unique 0-based indices."""
    if max_index <= 0:
        raise ValueError("선택할 수 있는 항목이 없습니다.")
    text = raw.strip().lower()
    if allow_all and text in {"", "a", "all", "전체"}:
        return list(range(max_index))
    if not text:
        raise ValueError("번호를 입력해 주세요.")

    selected: list[int] = []
    seen: set[int] = set()
    for part in text.replace(" ", "").split(","):
        if not part:
            continue
        if "-" in part:
            bounds = part.split("-")
            if len(bounds) != 2 or not bounds[0].isdigit() or not bounds[1].isdigit():
                raise ValueError(f"잘못된 범위 형식입니다: '{part}' (예: 1-3)")
            start, end = int(bounds[0]), int(bounds[1])
            if start > end or start < 1 or end > max_index:
                raise ValueError(f"범위는 1~{max_index} 사이여야 합니다: '{part}'")
            rng = range(start - 1, end)
        else:
            if not part.isdigit():
                raise ValueError(f"숫자를 입력해 주세요: '{part}'")
            idx = int(part)
            if idx < 1 or idx > max_index:
                raise ValueError(f"번호는 1~{max_index} 사이여야 합니다: '{part}'")
            rng = range(idx - 1, idx)
        for i in rng:
            if i not in seen:
                seen.add(i)
                selected.append(i)

    if not selected:
        raise ValueError("유효한 번호가 선택되지 않았습니다.")
    return selected


def find_libreoffice(configured_path: str = "") -> str | None:
    """Locate the LibreOffice soffice executable across Linux, macOS, and Windows."""
    if configured_path:
        candidate = Path(configured_path).expanduser()
        if candidate.is_file():
            return str(candidate)
        found = shutil.which(configured_path)
        if found:
            return found

    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found

    system = platform.system()
    candidates: list[Path] = []
    if system == "Darwin":
        candidates.append(Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
    elif system == "Windows":
        for root in (
            os.environ.get("PROGRAMFILES", r"C:\Program Files"),
            os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)"),
        ):
            candidates.append(Path(root) / "LibreOffice" / "program" / "soffice.exe")
    else:
        candidates.extend([Path("/usr/bin/soffice"), Path("/usr/local/bin/soffice")])

    for path in candidates:
        if path.is_file():
            return str(path)
    return None


def libreoffice_install_hint() -> str:
    system = platform.system()
    if system == "Darwin":
        return "brew install --cask libreoffice"
    if system == "Windows":
        return "winget install TheDocumentFoundation.LibreOffice"
    return "sudo apt update && sudo apt install -y libreoffice-impress fonts-noto-cjk"


def _unique_archive_path(done_dir: Path, filename: str) -> Path:
    target = done_dir / filename
    if not target.exists():
        return target
    src = Path(filename)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = done_dir / f"{src.stem}_{stamp}{src.suffix}"
    counter = 1
    while candidate.exists():
        candidate = done_dir / f"{src.stem}_{stamp}_{counter}{src.suffix}"
        counter += 1
    return candidate


def convert_pptx_to_pdf(
    src_pptx: Path,
    pdf_dir: Path,
    done_dir: Path,
    *,
    libreoffice_path: str = "",
    timeout_sec: int = 300,
) -> ConversionResult:
    """Convert one PPT/PPTX to PDF via headless LibreOffice and archive source on success."""
    if not src_pptx.is_file():
        return ConversionResult(source=src_pptx, success=False, error="원본 파일을 찾을 수 없습니다.")
    if src_pptx.suffix.lower() not in PPT_EXTENSIONS:
        return ConversionResult(source=src_pptx, success=False, error=f"지원하지 않는 확장자입니다: {src_pptx.suffix}")

    soffice = find_libreoffice(libreoffice_path)
    if not soffice:
        return ConversionResult(
            source=src_pptx,
            success=False,
            error=f"LibreOffice(soffice)가 설치되어 있지 않습니다. 설치 명령: {libreoffice_install_hint()}",
        )

    pdf_dir.mkdir(parents=True, exist_ok=True)
    done_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="onyx_lo_") as tmp:
        tmp_path = Path(tmp)
        out_tmp = tmp_path / "out"
        profile_tmp = tmp_path / "profile"
        out_tmp.mkdir()
        profile_tmp.mkdir()

        cmd = [
            soffice,
            "--headless",
            "--nologo",
            "--nodefault",
            "--norestore",
            "--nolockcheck",
            f"-env:UserInstallation={profile_tmp.resolve().as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(out_tmp),
            str(src_pptx.resolve()),
        ]
        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=timeout_sec,
                check=False,
            )
        except subprocess.TimeoutExpired:
            return ConversionResult(
                source=src_pptx,
                success=False,
                error=f"변환 시간 초과 ({timeout_sec}초)",
            )
        except OSError as exc:
            return ConversionResult(source=src_pptx, success=False, error=f"실행 오류: {exc}")

        if proc.returncode != 0:
            detail = (proc.stderr or proc.stdout or f"exit code {proc.returncode}").strip()
            return ConversionResult(source=src_pptx, success=False, error=detail.splitlines()[-1])

        generated = out_tmp / f"{src_pptx.stem}.pdf"
        if not generated.is_file():
            pdfs = list(out_tmp.glob("*.pdf"))
            if not pdfs:
                return ConversionResult(source=src_pptx, success=False, error="PDF 출력 파일이 생성되지 않았습니다.")
            generated = pdfs[0]

        if generated.stat().st_size == 0:
            return ConversionResult(source=src_pptx, success=False, error="생성된 PDF 파일이 비어 있습니다.")

        final_pdf = pdf_dir / f"{src_pptx.stem}.pdf"
        shutil.move(str(generated), str(final_pdf))

    archived = _unique_archive_path(done_dir, src_pptx.name)
    shutil.move(str(src_pptx), str(archived))
    return ConversionResult(
        source=src_pptx,
        success=True,
        pdf_path=final_pdf,
        moved_source_path=archived,
    )


class OnyxFileConnectorClient:
    """Thin client for Onyx v5.x File Connector REST API endpoints."""

    def __init__(self, base_url: str, api_token: str = "", timeout_sec: int = 120) -> None:
        self.base_url = base_url.strip().rstrip("/")
        self.api_token = api_token.strip()
        self.timeout_sec = timeout_sec
        self.session = requests.Session()
        self.logged_in_email: str = ""
        self._apply_token()

    def _apply_token(self) -> None:
        if self.api_token:
            self.session.headers["Authorization"] = f"Bearer {self.api_token}"
        else:
            self.session.headers.pop("Authorization", None)

    def configure(self, base_url: str, api_token: str) -> None:
        self.base_url = base_url.strip().rstrip("/")
        self.api_token = api_token.strip()
        self._apply_token()

    @property
    def auth_label(self) -> str:
        if self.api_token:
            return "API Key / PAT"
        if self.logged_in_email:
            return f"세션 ({self.logged_in_email})"
        return "미설정"

    @property
    def has_auth(self) -> bool:
        return bool(self.api_token or self.logged_in_email)

    def login_basic(self, email: str, password: str) -> None:
        """Authenticate in-memory with Onyx basic auth cookie (not saved to disk)."""
        self.api_token = ""
        self._apply_token()
        self.session.cookies.clear()
        url = f"{self.base_url}/api/auth/login"
        try:
            resp = self.session.post(
                url,
                data={"username": email, "password": password},
                timeout=30,
            )
        except requests.RequestException as exc:
            raise PipelineError(f"Onyx 서버에 연결할 수 없습니다 ({self.base_url}): {exc}") from exc
        if resp.status_code not in {200, 204}:
            raise PipelineError(f"로그인 실패 (HTTP {resp.status_code}): {self._extract_error(resp)}")
        self.logged_in_email = email

    def _request(self, method: str, path: str, **kwargs: Any) -> Any:
        url = f"{self.base_url}{path}"
        kwargs.setdefault("timeout", self.timeout_sec)
        try:
            resp = self.session.request(method, url, **kwargs)
        except requests.RequestException as exc:
            raise PipelineError(f"Onyx 서버 통신 실패 ({self.base_url}): {exc}") from exc

        if resp.status_code in {401, 403}:
            raise PipelineError(
                f"인증 또는 권한 오류 (HTTP {resp.status_code}). "
                "설정 메뉴([6])에서 관리자 API Key / PAT 또는 계정 로그인을 확인하세요."
            )
        if resp.status_code >= 400:
            raise PipelineError(f"Onyx API 오류 (HTTP {resp.status_code}): {self._extract_error(resp)}")

        if not resp.content:
            return None
        return resp.json()

    @staticmethod
    def _extract_error(resp: requests.Response) -> str:
        try:
            body = resp.json()
        except ValueError:
            return resp.text.strip()[:300] or "알 수 없는 오류"
        if isinstance(body, dict):
            return str(body.get("detail") or body.get("message") or body)[:300]
        return str(body)[:300]

    def list_file_connectors(self) -> list[dict[str, Any]]:
        connectors = self._request("GET", "/api/manage/admin/connector")
        file_conns = [c for c in connectors if c.get("source") == "file"]
        return sorted(file_conns, key=lambda c: int(c.get("id", 0)))

    def list_connector_files(self, connector_id: int) -> list[dict[str, Any]]:
        data = self._request("GET", f"/api/manage/admin/connector/{connector_id}/files")
        return list(data.get("files", []))

    def get_file_indexing_statuses(self) -> list[dict[str, Any]]:
        payload = {
            "source": "file",
            "get_all_connectors": True,
            "access_type_filters": [],
            "last_status_filters": [],
            "source_to_page": {},
        }
        groups = self._request("POST", "/api/manage/admin/connector/indexing-status", json=payload)
        statuses: list[dict[str, Any]] = []
        for group in groups or []:
            statuses.extend(group.get("indexing_statuses", []))
        return statuses

    def create_file_connector(self, name: str, pdf_paths: list[Path]) -> UploadResult:
        if not name.strip():
            raise PipelineError("커넥터 이름을 입력해 주세요.")
        if not pdf_paths:
            raise PipelineError("새 File Connector를 만들려면 최소 1개의 PDF 파일이 필요합니다.")

        handles = []
        try:
            multipart = []
            for path in pdf_paths:
                fh = path.open("rb")
                handles.append(fh)
                multipart.append(("files", (path.name, fh, "application/pdf")))
            uploaded = self._request(
                "POST",
                "/api/manage/admin/connector/file/upload",
                params={"unzip": "false"},
                files=multipart,
            )
        finally:
            for fh in handles:
                fh.close()

        file_paths = uploaded["file_paths"]
        file_names = uploaded["file_names"]
        payload = {
            "name": name.strip(),
            "source": "file",
            "input_type": "load_state",
            "connector_specific_config": {
                "file_locations": file_paths,
                "file_names": file_names,
            },
            "refresh_freq": None,
            "prune_freq": None,
            "access_type": "public",
        }
        self._request("POST", "/api/manage/admin/connector-with-mock-credential", json=payload)

        created_id = -1
        for conn in reversed(self.list_file_connectors()):
            if conn.get("name") == name.strip():
                created_id = int(conn["id"])
                break

        return UploadResult(
            connector_id=created_id,
            connector_name=name.strip(),
            uploaded_files=[p.name for p in pdf_paths],
            replaced_files=[],
            created_connector=True,
            total_connector_files=len(file_names),
        )

    def upload_to_connector(
        self,
        connector_id: int,
        connector_name: str,
        pdf_paths: list[Path],
        *,
        replace_existing: bool = True,
    ) -> UploadResult:
        if not pdf_paths:
            raise PipelineError("업로드할 PDF 파일이 없습니다.")

        ids_to_remove: list[str] = []
        replaced_names: list[str] = []
        if replace_existing:
            target_names = {p.name for p in pdf_paths}
            for item in self.list_connector_files(connector_id):
                if item.get("file_name") in target_names:
                    ids_to_remove.append(str(item["file_id"]))
                    replaced_names.append(str(item["file_name"]))

        handles = []
        try:
            multipart = []
            for path in pdf_paths:
                fh = path.open("rb")
                handles.append(fh)
                multipart.append(("files", (path.name, fh, "application/pdf")))
            updated = self._request(
                "POST",
                f"/api/manage/admin/connector/{connector_id}/files/update",
                files=multipart,
                data={"file_ids_to_remove": json.dumps(ids_to_remove)},
            )
        finally:
            for fh in handles:
                fh.close()

        return UploadResult(
            connector_id=connector_id,
            connector_name=connector_name or f"Connector #{connector_id}",
            uploaded_files=[p.name for p in pdf_paths],
            replaced_files=replaced_names,
            created_connector=False,
            total_connector_files=len(updated.get("file_names", [])),
        )
