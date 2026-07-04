from __future__ import annotations

import argparse
import json
import mimetypes
import os
import re
import socket
import subprocess
import sys
import threading
import time
import webbrowser
from dataclasses import dataclass, field
from datetime import date, datetime
from http import HTTPStatus
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Callable, Iterable
from urllib.parse import parse_qs, quote, unquote, urlparse
from urllib.error import HTTPError
from urllib.request import Request as UrlRequest
from urllib.request import urlopen


HOST = "127.0.0.1"
PORT = 8765
API_VERSION = "20260703-skill-rules"
MAX_LOG_LINES = 800
REPORT_SUFFIXES = {".pdf", ".docx", ".xlsx"}
INTELLIGENCE_CACHE_NAME = "intelligence_items_latest.json"
DAILY_BRIEF_SKILL_DIR = Path("skills") / "research-policy-daily-brief"
MONITOR_ITEM_LIMIT = 12
ITEMS_PAGE_SIZE = 10
ITEMS_PAGE_SIZE_MAX = 100
OUTPUT_DIR_NAME_RE = re.compile(r"^outputs_refresh_(\d{8})_daily$")
CRAWL_ESTIMATED_SECONDS = 90 * 60
CRAWL_RUNNING_MAX_PERCENT = 95
PROGRESS_EVENT_KEYWORDS = (
    "全链路并行抓取",
    "开始抓取",
    "完成：",
    "提取",
    "写入",
    "导出",
    "生成",
    "失败",
    "ERROR",
    "WARNING",
    "parallel crawl",
    "start crawl",
    "completed:",
    "extracted",
    "wrote",
    "exported",
    "generated",
)
DEFAULT_LLM_MODEL = "deepseek-v4-pro"
DEFAULT_LLM_API_BASE = "https://api.deepseek.com"


class LlmApiError(RuntimeError):
    def __init__(self, message: str, retryable: bool = True) -> None:
        super().__init__(message)
        self.retryable = retryable


@dataclass(frozen=True)
class AppPaths:
    workspace: Path
    output_root: Path
    app_data_dir: Path
    cookie_dir: Path
    pwa_dir: Path


@dataclass(frozen=True)
class CandidateBundleSelection:
    path: Path
    output_dir: Path
    as_of: date
    used_fallback: bool = False


CommandRunner = Callable[[list[str], Path, Callable[[str], None]], int]
SummaryGenerator = Callable[[dict, str, str, str], dict]
LlmCaller = Callable[[str, str, str, str, str], dict]
FileOpener = Callable[[Path], None]


@dataclass
class AppState:
    paths: AppPaths
    command_runner: CommandRunner | None = None
    summary_generator: SummaryGenerator | None = None
    file_opener: FileOpener | None = None
    lock: threading.Lock = field(default_factory=threading.Lock)
    job: dict = field(
        default_factory=lambda: {
            "status": "idle",
            "kind": "",
            "as_of": "",
            "started_at": "",
            "finished_at": "",
            "return_code": None,
            "message": "",
        }
    )
    log_lines: list[str] = field(default_factory=list)
    job_thread: threading.Thread | None = None

    def snapshot(self) -> dict:
        with self.lock:
            job = dict(self.job)
            log_tail = list(self.log_lines[-200:])
        return {
            "api_version": API_VERSION,
            "job": job,
            "log_tail": log_tail,
            "outputs": list_output_files(self.paths.output_root),
            "monitor": build_monitor_snapshot(self.paths, job, log_tail),
        }

    def append_log(self, text: str) -> None:
        with self.lock:
            self.log_lines.extend(text.splitlines())
            if len(self.log_lines) > MAX_LOG_LINES:
                self.log_lines = self.log_lines[-MAX_LOG_LINES:]

    def start_crawl(self, as_of: date, python_executable: str = sys.executable) -> dict:
        crawl_command = build_crawl_command(self.paths, as_of, python_executable=python_executable)
        login_command = build_wechat_login_command(self.paths, python_executable=python_executable)
        check_command = build_wechat_check_command(self.paths, python_executable=python_executable)
        return self._start_crawl_job(
            as_of=as_of,
            crawl_command=crawl_command,
            login_command=login_command,
            check_command=check_command,
        )

    def start_wechat_login(self, python_executable: str = sys.executable) -> dict:
        command = build_wechat_login_command(self.paths, python_executable=python_executable)
        return self._start_job("wechat_login", "", command)

    def open_file(self, requested_path: str) -> dict:
        file_path = resolve_download_path(self.paths.output_root, requested_path)
        opener = self.file_opener or open_local_file
        opener(file_path)
        return {"opened": True, "path": str(file_path)}

    def _update_job_message(self, message: str) -> None:
        with self.lock:
            self.job["message"] = message

    def _start_crawl_job(
        self,
        as_of: date,
        crawl_command: list[str],
        login_command: list[str],
        check_command: list[str],
    ) -> dict:
        with self.lock:
            if self.job.get("status") == "running":
                return {"started": False, "job": dict(self.job)}
            self.log_lines = []
            self.job = {
                "status": "running",
                "kind": "crawl",
                "as_of": as_of.isoformat(),
                "started_at": datetime.now().isoformat(timespec="seconds"),
                "finished_at": "",
                "return_code": None,
                "message": "checking wechat login",
            }
            started_job = dict(self.job)

        self.paths.output_root.mkdir(parents=True, exist_ok=True)
        self.paths.cookie_dir.mkdir(parents=True, exist_ok=True)
        runner = self.command_runner or default_command_runner

        def run_step(command: list[str]) -> int:
            self.append_log("$ " + " ".join(command))
            return runner(command, self.paths.workspace, self.append_log)

        def worker() -> None:
            return_code = 1
            try:
                if has_wechat_storage_state(self.paths):
                    self.append_log("Checking WeChat public account login state.")
                    check_code = run_step(check_command)
                    if check_code == 0:
                        self.append_log("WeChat token is available; starting crawler.")
                    else:
                        self._update_job_message("waiting for wechat scan")
                        self.append_log("WeChat token is unavailable; opening login window.")
                        login_code = run_step(login_command)
                        if login_code != 0:
                            return_code = login_code
                            status = "failed"
                            message = f"wechat login exited with code {login_code}"
                            raise RuntimeError(message)
                else:
                    self._update_job_message("waiting for wechat scan")
                    self.append_log("No WeChat login state found; opening login window.")
                    login_code = run_step(login_command)
                    if login_code != 0:
                        return_code = login_code
                        status = "failed"
                        message = f"wechat login exited with code {login_code}"
                        raise RuntimeError(message)

                self._update_job_message("running crawler")
                return_code = run_step(crawl_command)
                status = "success" if return_code == 0 else "failed"
                message = "completed" if return_code == 0 else f"exited with code {return_code}"
            except Exception as exc:
                if "status" not in locals():
                    status = "failed"
                    message = str(exc)
                self.append_log(f"ERROR: {exc}")
            with self.lock:
                self.job.update(
                    {
                        "status": status,
                        "finished_at": datetime.now().isoformat(timespec="seconds"),
                        "return_code": return_code,
                        "message": message,
                    }
                )

        self.job_thread = threading.Thread(target=worker, daemon=True)
        self.job_thread.start()
        return {"started": True, "job": started_job}

    def start_generate_brief(
        self,
        as_of: date,
        api_key: str,
        api_base: str = DEFAULT_LLM_API_BASE,
        model: str = DEFAULT_LLM_MODEL,
        python_executable: str = sys.executable,
    ) -> dict:
        selection = find_candidate_bundle_selection(self.paths, as_of)
        if selection is None:
            return {"started": False, "error": "未找到日报候选包。请先点击“开始爬取”，爬取完成后再生成日报。", "job": self.snapshot()["job"]}
        clean_api_key = normalize_api_key(api_key)
        if not clean_api_key:
            return {"started": False, "error": "请填写大模型 API Key。", "job": self.snapshot()["job"]}
        manual_summary_path = build_manual_summary_path(selection.output_dir, selection.as_of)
        command = build_repair_command(
            self.paths,
            selection.as_of,
            manual_summary_path,
            python_executable=python_executable,
            output_dir=selection.output_dir,
        )
        notice = ""
        if selection.used_fallback:
            notice = f"using latest available data: requested {as_of.isoformat()}, using {selection.as_of.isoformat()}"
        return self._start_generate_brief_job(
            as_of=selection.as_of,
            candidate_bundle_path=selection.path,
            manual_summary_path=manual_summary_path,
            command=command,
            api_key=clean_api_key,
            api_base=api_base.strip() or DEFAULT_LLM_API_BASE,
            model=model.strip() or DEFAULT_LLM_MODEL,
            notice=notice,
        )

    def _start_job(self, kind: str, as_of_text: str, command: list[str]) -> dict:
        with self.lock:
            if self.job.get("status") == "running":
                return {"started": False, "job": dict(self.job)}
            self.log_lines = []
            self.job = {
                "status": "running",
                "kind": kind,
                "as_of": as_of_text,
                "started_at": datetime.now().isoformat(timespec="seconds"),
                "finished_at": "",
                "return_code": None,
                "message": "running",
            }
            started_job = dict(self.job)

        self.paths.output_root.mkdir(parents=True, exist_ok=True)
        self.paths.cookie_dir.mkdir(parents=True, exist_ok=True)
        runner = self.command_runner or default_command_runner
        self.append_log("$ " + " ".join(command))

        def worker() -> None:
            try:
                return_code = runner(command, self.paths.workspace, self.append_log)
                status = "success" if return_code == 0 else "failed"
                message = "completed" if return_code == 0 else f"exited with code {return_code}"
            except Exception as exc:
                return_code = 1
                status = "failed"
                message = str(exc)
                self.append_log(f"ERROR: {exc}")
            with self.lock:
                self.job.update(
                    {
                        "status": status,
                        "finished_at": datetime.now().isoformat(timespec="seconds"),
                        "return_code": return_code,
                        "message": message,
                    }
                )

        self.job_thread = threading.Thread(target=worker, daemon=True)
        self.job_thread.start()
        return {"started": True, "job": started_job}

    def _start_generate_brief_job(
        self,
        as_of: date,
        candidate_bundle_path: Path,
        manual_summary_path: Path,
        command: list[str],
        api_key: str,
        api_base: str,
        model: str,
        notice: str = "",
    ) -> dict:
        with self.lock:
            if self.job.get("status") == "running":
                return {"started": False, "job": dict(self.job)}
            self.log_lines = []
            self.job = {
                "status": "running",
                "kind": "generate_brief",
                "as_of": as_of.isoformat(),
                "started_at": datetime.now().isoformat(timespec="seconds"),
                "finished_at": "",
                "return_code": None,
                "message": "generating manual summary",
            }
            started_job = dict(self.job)

        self.paths.output_root.mkdir(parents=True, exist_ok=True)
        runner = self.command_runner or default_command_runner
        summary_generator = self.summary_generator or build_manual_summary_from_bundle
        if notice:
            self.append_log(notice)

        def worker() -> None:
            try:
                self.append_log(f"Reading candidate bundle: {candidate_bundle_path}")
                candidate_bundle = json.loads(candidate_bundle_path.read_text(encoding="utf-8"))
                self.append_log(f"Calling large model for manual selection: {model}")
                if self.summary_generator:
                    manual_summary = summary_generator(candidate_bundle, api_key, api_base, model)
                else:
                    manual_summary = build_manual_summary_from_bundle(
                        candidate_bundle,
                        api_key=api_key,
                        api_base=api_base,
                        model=model,
                        skill_text=load_daily_brief_skill_text(self.paths.workspace),
                    )
                manual_summary_path.parent.mkdir(parents=True, exist_ok=True)
                manual_summary_path.write_text(json.dumps(manual_summary, ensure_ascii=False, indent=2), encoding="utf-8")
                self.append_log(f"Wrote manual summary: {manual_summary_path}")
                self.append_log("$ " + " ".join(command))
                return_code = runner(command, self.paths.workspace, self.append_log)
                status = "success" if return_code == 0 else "failed"
                message = "completed" if return_code == 0 else f"exited with code {return_code}"
            except Exception as exc:
                return_code = 1
                status = "failed"
                message = str(exc)
                self.append_log(f"ERROR: {exc}")
            with self.lock:
                self.job.update(
                    {
                        "status": status,
                        "finished_at": datetime.now().isoformat(timespec="seconds"),
                        "return_code": return_code,
                        "message": message,
                    }
                )

        self.job_thread = threading.Thread(target=worker, daemon=True)
        self.job_thread.start()
        return {"started": True, "job": started_job}

    def wait_for_job(self, timeout: float | None = None) -> None:
        thread = self.job_thread
        if thread is not None:
            thread.join(timeout=timeout)


def resolve_paths(workspace: Path | None = None) -> AppPaths:
    root = (workspace or Path(__file__).resolve().parents[1]).resolve()
    app_data_dir = root / "app_data"
    return AppPaths(
        workspace=root,
        output_root=root / "outputs_app",
        app_data_dir=app_data_dir,
        cookie_dir=app_data_dir / "wechat_state",
        pwa_dir=root / "pwa",
    )


def build_output_dir(output_root: Path, as_of: date) -> Path:
    return output_root / f"outputs_refresh_{as_of.strftime('%Y%m%d')}_daily"


def build_crawl_command(
    paths: AppPaths,
    as_of: date,
    python_executable: str = sys.executable,
) -> list[str]:
    return [
        python_executable,
        "gov_policy_agent.py",
        "--as-of",
        as_of.isoformat(),
        "--output-dir",
        str(build_output_dir(paths.output_root, as_of)),
        "--report-bundles",
        "summary",
        "--pdf-engine",
        "auto",
        "--enable-wechat-search",
        "--cookie-dir",
        str(paths.cookie_dir),
        "--parallel-workers",
        "8",
        "--disable-playwright-repair",
        "--disable-llm-review",
        "--verbose",
    ]


def build_wechat_login_command(
    paths: AppPaths,
    python_executable: str = sys.executable,
) -> list[str]:
    return [
        python_executable,
        "gov_policy_agent.py",
        "--wechat-login",
        "--cookie-dir",
        str(paths.cookie_dir),
    ]


def build_wechat_check_command(
    paths: AppPaths,
    python_executable: str = sys.executable,
) -> list[str]:
    return [
        python_executable,
        "gov_policy_agent.py",
        "--wechat-check",
        "--cookie-dir",
        str(paths.cookie_dir),
    ]


def has_wechat_storage_state(paths: AppPaths) -> bool:
    storage_state_path = paths.cookie_dir / "storage_state.json"
    return storage_state_path.is_file() and storage_state_path.stat().st_size > 0


def build_manual_summary_path(output_dir: Path, as_of: date) -> Path:
    return output_dir / ".runtime" / f"codex_manual_summary_{as_of.strftime('%Y%m%d')}_daily.json"


def build_repair_command(
    paths: AppPaths,
    as_of: date,
    manual_summary_path: Path,
    python_executable: str = sys.executable,
    output_dir: Path | None = None,
) -> list[str]:
    repair_output_dir = output_dir or build_output_dir(paths.output_root, as_of)
    return [
        python_executable,
        "gov_policy_agent.py",
        "--as-of",
        as_of.isoformat(),
        "--output-dir",
        str(repair_output_dir),
        "--report-bundles",
        "summary",
        "--pdf-engine",
        "auto",
        "--enable-wechat-search",
        "--cookie-dir",
        str(paths.cookie_dir),
        "--parallel-workers",
        "8",
        "--repair-only",
        "--manual-summary-json",
        str(manual_summary_path),
        "--strict-report-narratives",
        "--disable-playwright-repair",
        "--disable-llm-review",
        "--verbose",
    ]


def find_candidate_bundle(output_dir: Path) -> Path | None:
    runtime_dir = output_dir / ".runtime"
    if not runtime_dir.exists():
        return None
    candidates: list[Path] = []
    candidates.extend(path for path in runtime_dir.glob("*候选包*.json") if path.is_file())
    candidates.extend(path for path in runtime_dir.glob("candidate_bundle_*.json") if path.is_file())
    if not candidates:
        return None
    return max(candidates, key=lambda path: path.stat().st_mtime)


def parse_output_dir_date(output_dir: Path) -> date | None:
    match = OUTPUT_DIR_NAME_RE.match(output_dir.name)
    if not match:
        return None
    try:
        return datetime.strptime(match.group(1), "%Y%m%d").date()
    except ValueError:
        return None


def iter_candidate_output_dirs(paths: AppPaths) -> Iterable[Path]:
    seen: set[Path] = set()
    for base_dir in (paths.output_root, paths.workspace):
        if not base_dir.exists():
            continue
        for output_dir in base_dir.glob("outputs_refresh_*_daily"):
            if not output_dir.is_dir():
                continue
            resolved = output_dir.resolve()
            if resolved in seen:
                continue
            seen.add(resolved)
            yield output_dir


def find_candidate_bundle_selection(paths: AppPaths, requested_as_of: date) -> CandidateBundleSelection | None:
    preferred_output_dir = build_output_dir(paths.output_root, requested_as_of)
    preferred_candidate = find_candidate_bundle(preferred_output_dir)
    if preferred_candidate is not None:
        return CandidateBundleSelection(preferred_candidate, preferred_output_dir, requested_as_of)

    selections: list[CandidateBundleSelection] = []
    for output_dir in iter_candidate_output_dirs(paths):
        candidate_path = find_candidate_bundle(output_dir)
        output_as_of = parse_output_dir_date(output_dir)
        if candidate_path is None or output_as_of is None:
            continue
        selections.append(CandidateBundleSelection(candidate_path, output_dir, output_as_of, used_fallback=True))
    if not selections:
        return None
    return max(selections, key=lambda selection: (selection.path.stat().st_mtime, selection.as_of))


def default_command_runner(command: list[str], cwd: Path, on_output: Callable[[str], None]) -> int:
    process = subprocess.Popen(
        command,
        cwd=str(cwd),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    assert process.stdout is not None
    for line in process.stdout:
        on_output(line.rstrip("\n"))
    return process.wait()


def normalize_api_base(api_base: str) -> str:
    base = (api_base or DEFAULT_LLM_API_BASE).strip().rstrip("/")
    base = re.sub(r"/(?:v1/)?(?:chat/completions|responses)$", "", base, flags=re.I)
    if re.match(r"^https://api\.deepseek\.com(?:/v1)?$", base, flags=re.I):
        return "https://api.deepseek.com"
    return base if base.endswith("/v1") else f"{base}/v1"


def normalize_api_key(api_key: str) -> str:
    key = (api_key or "").strip().strip("'\"")
    key = re.sub(r"^Bearer\s+", "", key, flags=re.I).strip()
    return re.sub(r"\s+", "", key)


def format_llm_http_error(error: HTTPError, api_base: str) -> str:
    body = ""
    try:
        body = error.read().decode("utf-8", errors="replace").strip()
    except Exception:
        body = ""
    if error.code == 401:
        if "deepseek" in api_base.lower():
            return (
                "DeepSeek API 鉴权失败（401）。请检查：1）API Key 是否来自 platform.deepseek.com；"
                "2）是否只粘贴 sk-...，不要带 Bearer；3）Key 是否已启用且账号有可用余额。"
            )
        return "大模型 API 鉴权失败（401）。请检查 API Key 是否正确、是否带错服务商。"
    if error.code == 403:
        return "大模型 API 无权限访问（403）。请检查账号权限、模型权限或额度状态。"
    detail = f"；返回内容：{body[:500]}" if body else ""
    return f"大模型 API HTTP {error.code}: {error.reason}{detail}"


def should_use_responses_api(api_base: str, model: str) -> bool:
    target = f"{api_base} {model}".lower()
    return "deepseek" not in target


def call_llm_json(system_prompt: str, user_prompt: str, model: str, api_base: str, api_key: str) -> dict:
    normalized_base = normalize_api_base(api_base)
    if not should_use_responses_api(normalized_base, model):
        return call_chat_completions_json(system_prompt, user_prompt, model, normalized_base, api_key)
    try:
        return call_responses_json(system_prompt, user_prompt, model, normalized_base, api_key)
    except Exception:
        return call_chat_completions_json(system_prompt, user_prompt, model, normalized_base, api_key)


def call_responses_json(system_prompt: str, user_prompt: str, model: str, api_base: str, api_key: str) -> dict:
    body = json.dumps(
        {
            "model": model or DEFAULT_LLM_MODEL,
            "input": [
                {"role": "system", "content": [{"type": "input_text", "text": system_prompt}]},
                {"role": "user", "content": [{"type": "input_text", "text": user_prompt}]},
            ],
            "text": {"format": {"type": "json_object"}},
        },
        ensure_ascii=False,
    ).encode("utf-8")
    request = UrlRequest(
        f"{api_base}/responses",
        data=body,
        headers={
            "Authorization": f"Bearer {normalize_api_key(api_key)}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urlopen(request, timeout=180) as response:
            payload = json.loads(response.read().decode("utf-8"))
    except HTTPError as exc:
        raise LlmApiError(format_llm_http_error(exc, api_base), retryable=exc.code not in {401, 403}) from exc
    output_text = str(payload.get("output_text") or "")
    if not output_text:
        chunks: list[str] = []
        for output in payload.get("output", []):
            for content in output.get("content", []):
                text = content.get("text") if isinstance(content, dict) else ""
                if text:
                    chunks.append(str(text))
        output_text = "\n".join(chunks)
    return extract_json_object(output_text)


def call_chat_completions_json(system_prompt: str, user_prompt: str, model: str, api_base: str, api_key: str) -> dict:
    selected_model = model or DEFAULT_LLM_MODEL
    payload = {
        "model": selected_model,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        "response_format": {"type": "json_object"},
        "stream": False,
    }
    if is_deepseek_request(api_base, selected_model):
        payload["thinking"] = {"type": "disabled"}
    else:
        payload["temperature"] = 0.2
    try:
        return post_chat_completions_json(api_base, api_key, payload)
    except LlmApiError as exc:
        if not exc.retryable:
            raise
        payload.pop("response_format", None)
        return post_chat_completions_json(api_base, api_key, payload)
    except Exception:
        payload.pop("response_format", None)
        return post_chat_completions_json(api_base, api_key, payload)


def post_chat_completions_json(api_base: str, api_key: str, payload: dict) -> dict:
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    request = UrlRequest(
        f"{api_base}/chat/completions",
        data=body,
        headers={
            "Authorization": f"Bearer {normalize_api_key(api_key)}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urlopen(request, timeout=180) as response:
            payload = json.loads(response.read().decode("utf-8"))
    except HTTPError as exc:
        raise LlmApiError(format_llm_http_error(exc, api_base), retryable=exc.code not in {401, 403}) from exc
    choices = payload.get("choices") if isinstance(payload, dict) else []
    if not choices:
        raise ValueError("Chat completions response missing choices")
    message = choices[0].get("message", {}) if isinstance(choices[0], dict) else {}
    return extract_json_object(str(message.get("content") or ""))


def is_deepseek_request(api_base: str, model: str) -> bool:
    return "deepseek" in f"{api_base} {model}".lower()


def extract_json_object(text: str) -> dict:
    stripped = text.strip()
    if stripped.startswith("```"):
        stripped = re.sub(r"^```(?:json)?\s*", "", stripped)
        stripped = re.sub(r"\s*```$", "", stripped)
    try:
        payload = json.loads(stripped)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", stripped, re.S)
        if not match:
            raise
        payload = json.loads(match.group(0))
    if not isinstance(payload, dict):
        raise ValueError("LLM response JSON must be an object")
    return payload


def build_manual_summary_from_bundle(
    candidate_bundle: dict,
    api_key: str,
    api_base: str = DEFAULT_LLM_API_BASE,
    model: str = DEFAULT_LLM_MODEL,
    llm_caller: LlmCaller = call_llm_json,
    skill_text: str | None = None,
) -> dict:
    compact_bundle = {
        key: [compact_candidate(item) for item in candidate_bundle.get(key, []) if isinstance(item, dict)]
        for key in ("policy_items", "external_records", "case_records")
    }
    system_prompt = build_manual_summary_system_prompt(skill_text if skill_text is not None else load_daily_brief_skill_text(Path.cwd()))
    user_prompt = json.dumps(compact_bundle, ensure_ascii=False)
    result = llm_caller(system_prompt, user_prompt, model, api_base, api_key)
    return normalize_manual_summary_result(compact_bundle, result)


def build_manual_summary_system_prompt(skill_text: str = "") -> str:
    base_prompt = (
        "你是中文科研政策日报编辑。请从候选包中筛选最适合进入日报的条目，并为每条生成 key_point 和 summary。"
        "政策信息只保留有申报、管理、评价、平台、资金、指南等行动价值的内容；行业热点保留与AI、算力、芯片、云、服务器、机器人等相关的高价值动态；"
        "案例信息只保留负面、问责、违规、科研诚信或资金使用风险案例。剔除普通会议、培训、科普活动、正面名单宣传、列表页和低价值新闻。"
    )
    skill_rules = clean_text(skill_text)
    if skill_rules:
        base_prompt += (
            "\n\n以下是随程序打包的 research-policy-daily-brief skill 规则。筛选、归类、剔除和摘要生成时必须严格优先遵守这些规则；"
            "如果候选条目与 skill 规则冲突，必须剔除，不得为了凑数量保留。"
            "\n<research-policy-daily-brief-skill>\n"
            f"{skill_rules}"
            "\n</research-policy-daily-brief-skill>"
        )
    return (
        base_prompt
        + "\n\n返回JSON对象，必须包含 policy_items、external_records、case_records 三个数组；"
        "每个对象必须包含 id、key_point、summary。只返回JSON，不要输出解释。"
    )


def load_daily_brief_skill_text(workspace: Path) -> str:
    skill_dir = workspace / DAILY_BRIEF_SKILL_DIR
    skill_path = skill_dir / "SKILL.md"
    parts: list[str] = []
    if skill_path.is_file():
        parts.append(skill_path.read_text(encoding="utf-8"))
    references_dir = skill_dir / "references"
    if references_dir.is_dir():
        for reference_path in sorted(references_dir.glob("*.md")):
            parts.append(f"\n\n# Reference: {reference_path.name}\n" + reference_path.read_text(encoding="utf-8"))
    return "\n".join(parts)


def compact_candidate(item: dict) -> dict:
    return {
        "id": clean_text(item.get("id")),
        "title": clean_text(item.get("title")),
        "publisher": clean_text(item.get("publisher")),
        "publish_time": clean_text(item.get("publish_time")),
        "url": clean_text(item.get("url")),
        "category": clean_text(item.get("category")),
        "action": clean_text(item.get("action")),
        "source_text": truncate_text(clean_text(item.get("source_text")), 1800),
    }


def normalize_manual_summary_result(candidate_bundle: dict, result: dict) -> dict:
    normalized: dict[str, list[dict[str, str]]] = {
        "policy_items": [],
        "external_records": [],
        "case_records": [],
    }
    for key in normalized:
        candidates = {
            clean_text(item.get("id")): item
            for item in candidate_bundle.get(key, [])
            if clean_text(item.get("id"))
        }
        selected_items = result.get(key, [])
        if not isinstance(selected_items, list):
            selected_items = []
        seen_ids: set[str] = set()
        for selected in selected_items:
            if not isinstance(selected, dict):
                continue
            item_id = clean_text(selected.get("id"))
            key_point = clean_text(selected.get("key_point"))
            summary = clean_text(selected.get("summary"))
            candidate = candidates.get(item_id)
            if not candidate or item_id in seen_ids or not key_point or not summary:
                continue
            seen_ids.add(item_id)
            normalized[key].append(
                {
                    "id": item_id,
                    "title": clean_text(candidate.get("title")),
                    "url": clean_text(candidate.get("url")),
                    "key_point": key_point,
                    "summary": summary,
                }
            )
    return normalized


def list_output_files(output_root: Path) -> list[dict]:
    if not output_root.exists():
        return []
    files: list[dict] = []
    for path in output_root.rglob("*"):
        if not path.is_file() or path.suffix.lower() not in REPORT_SUFFIXES:
            continue
        relative_path = path.relative_to(output_root).as_posix()
        quoted_path = quote(relative_path)
        files.append(
            {
                "name": path.name,
                "relative_path": relative_path,
                "size": path.stat().st_size,
                "modified_at": datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds"),
                "download_url": f"/api/download?path={quoted_path}",
                "open_url": f"/api/open-file?path={quoted_path}",
            }
        )
    return sorted(files, key=lambda item: item["name"])


def build_monitor_snapshot(paths: AppPaths, job: dict, log_lines: list[str]) -> dict:
    current_output_dir = resolve_current_output_dir(paths.output_root, job)
    latest_cache_path = find_latest_intelligence_cache(paths, current_output_dir)
    latest_data = build_latest_data_summary(latest_cache_path, paths.workspace) if latest_cache_path else {}
    latest_data_as_of = str(latest_data.get("as_of") or "")
    job_as_of = str(job.get("as_of") or "")
    return {
        "running": job.get("status") == "running",
        "current_output_dir": str(current_output_dir) if current_output_dir else "",
        "current_output_dir_exists": bool(current_output_dir and current_output_dir.exists()),
        "data_available": bool(latest_data),
        "data_is_current_run": bool(job_as_of and latest_data_as_of == job_as_of),
        "latest_data": latest_data,
        "progress": build_progress_summary(log_lines, job=job),
    }


def resolve_current_output_dir(output_root: Path, job: dict) -> Path | None:
    as_of_text = str(job.get("as_of") or "")
    if not as_of_text:
        return None
    try:
        return build_output_dir(output_root, datetime.strptime(as_of_text, "%Y-%m-%d").date())
    except ValueError:
        return None


def find_latest_intelligence_cache(paths: AppPaths, preferred_output_dir: Path | None = None) -> Path | None:
    preferred = preferred_output_dir / ".runtime" / INTELLIGENCE_CACHE_NAME if preferred_output_dir else None
    if preferred and preferred.is_file():
        return preferred
    candidates: list[Path] = []
    if paths.output_root.exists():
        candidates.extend(path for path in paths.output_root.rglob(INTELLIGENCE_CACHE_NAME) if path.is_file())
    if paths.workspace.exists():
        for output_dir in paths.workspace.glob("outputs_refresh_*_daily"):
            cache_path = output_dir / ".runtime" / INTELLIGENCE_CACHE_NAME
            if cache_path.is_file():
                candidates.append(cache_path)
    if not candidates:
        return None
    return max(candidates, key=lambda path: path.stat().st_mtime)


def build_latest_data_summary(cache_path: Path, output_root: Path) -> dict:
    try:
        payload = json.loads(cache_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        return {
            "cache_path": str(cache_path),
            "error": f"无法读取实时数据缓存：{exc}",
        }
    if not isinstance(payload, dict):
        return {
            "cache_path": str(cache_path),
            "error": "实时数据缓存格式不是对象",
        }
    counts = {
        "raw_policy_count": int_or_zero(payload.get("raw_policy_count")),
        "filtered_policy_count": int_or_zero(payload.get("filtered_policy_count")),
        "external_record_count": int_or_zero(payload.get("external_record_count")),
        "case_record_count": int_or_zero(payload.get("case_record_count")),
        "failure_count": int_or_zero(payload.get("failure_count")),
    }
    return {
        "cache_path": str(cache_path),
        "relative_cache_path": safe_relative_path(cache_path, output_root),
        "generated_at": str(payload.get("generated_at") or ""),
        "as_of": str(payload.get("as_of") or payload.get("report_date") or ""),
        "report_date": str(payload.get("report_date") or ""),
        "partial": bool(payload.get("partial", False)),
        "counts": counts,
        "sections": [
            build_item_section("policy_items", "政策信息", payload.get("policy_items")),
            build_item_section("external_records", "行业热点", payload.get("external_records")),
            build_item_section("case_records", "案例信息", payload.get("case_records")),
            build_item_section("failures", "失败记录", payload.get("failures"), is_failure=True),
        ],
    }


def build_item_section(key: str, label: str, raw_items: Any, is_failure: bool = False) -> dict:
    items = raw_items if isinstance(raw_items, list) else []
    return {
        "key": key,
        "label": label,
        "count": len(items),
        "items": [summarize_failure_item(item) if is_failure else summarize_content_item(item) for item in items[:MONITOR_ITEM_LIMIT]],
    }


def build_items_page(
    paths: AppPaths,
    section_key: str,
    page: int,
    page_size: int = ITEMS_PAGE_SIZE,
    query: str = "",
) -> dict:
    latest_cache_path = find_latest_intelligence_cache(paths)
    if latest_cache_path is None:
        return {
            "section": section_key,
            "label": section_label(section_key),
            "page": 1,
            "page_size": normalize_page_size(page_size),
            "total_count": 0,
            "total_pages": 0,
            "query": clean_text(query),
            "items": [],
        }
    return build_items_page_from_cache(latest_cache_path, paths.output_root, section_key, page, page_size, query)


def build_items_page_from_cache(
    cache_path: Path,
    output_root: Path,
    section_key: str,
    page: int,
    page_size: int = ITEMS_PAGE_SIZE,
    query: str = "",
) -> dict:
    try:
        payload = json.loads(cache_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        return {
            "section": section_key,
            "label": section_label(section_key),
            "page": 1,
            "page_size": normalize_page_size(page_size),
            "total_count": 0,
            "total_pages": 0,
            "query": clean_text(query),
            "items": [],
            "error": f"无法读取实时数据缓存：{exc}",
        }
    payload = payload if isinstance(payload, dict) else {}
    normalized_section = normalize_section_key(section_key)
    raw_items = payload.get(normalized_section)
    items = raw_items if isinstance(raw_items, list) else []
    search_query = clean_text(query)
    if search_query:
        items = [item for item in items if item_matches_query(item, search_query)]
    safe_page_size = normalize_page_size(page_size)
    total_count = len(items)
    total_pages = (total_count + safe_page_size - 1) // safe_page_size if total_count else 0
    safe_page = normalize_page(page, total_pages)
    start = (safe_page - 1) * safe_page_size
    end = start + safe_page_size
    is_failure = normalized_section == "failures"
    return {
        "section": normalized_section,
        "label": section_label(normalized_section),
        "cache_path": str(cache_path),
        "relative_cache_path": safe_relative_path(cache_path, output_root),
        "as_of": str(payload.get("as_of") or payload.get("report_date") or ""),
        "partial": bool(payload.get("partial", False)),
        "page": safe_page,
        "page_size": safe_page_size,
        "total_count": total_count,
        "total_pages": total_pages,
        "query": search_query,
        "items": [
            summarize_failure_item(item) if is_failure else summarize_content_item(item)
            for item in items[start:end]
        ],
    }


def normalize_section_key(section_key: str) -> str:
    allowed = {"policy_items", "external_records", "case_records", "failures"}
    return section_key if section_key in allowed else "policy_items"


def section_label(section_key: str) -> str:
    labels = {
        "policy_items": "政策信息",
        "external_records": "行业热点",
        "case_records": "案例信息",
        "failures": "失败记录",
    }
    return labels.get(normalize_section_key(section_key), "政策信息")


def normalize_page_size(page_size: int) -> int:
    try:
        parsed = int(page_size)
    except (TypeError, ValueError):
        parsed = ITEMS_PAGE_SIZE
    return max(1, min(ITEMS_PAGE_SIZE_MAX, parsed))


def normalize_page(page: int, total_pages: int) -> int:
    try:
        parsed = int(page)
    except (TypeError, ValueError):
        parsed = 1
    if total_pages <= 0:
        return 1
    return max(1, min(total_pages, parsed))


def item_matches_query(raw_item: Any, query: str) -> bool:
    item = raw_item if isinstance(raw_item, dict) else {}
    needle = query.casefold()
    haystack_parts: list[str] = []
    for key in (
        "title",
        "url",
        "source_name",
        "publish_date",
        "publish_at",
        "category",
        "action",
        "deadline_text",
        "summary",
        "key_point",
        "content",
        "error",
        "failure_attribution",
    ):
        value = item.get(key)
        if isinstance(value, str):
            haystack_parts.append(value)
    for key in ("topics", "keywords"):
        value = item.get(key)
        if isinstance(value, list):
            haystack_parts.extend(str(part) for part in value)
    return needle in " ".join(haystack_parts).casefold()


def summarize_content_item(raw_item: Any) -> dict:
    item = raw_item if isinstance(raw_item, dict) else {}
    return {
        "title": clean_text(item.get("title")),
        "url": clean_text(item.get("url")),
        "source_name": clean_text(item.get("source_name")),
        "publish_date": clean_text(item.get("publish_date") or item.get("publish_at")),
        "category": clean_text(item.get("category")),
        "action": clean_text(item.get("action")),
        "topics": normalize_topics(item.get("topics")),
        "deadline_text": clean_text(item.get("deadline_text")),
        "summary": first_non_empty(
            item.get("report_key_point"),
            item.get("summary"),
            item.get("report_summary"),
            item.get("requirement_summary"),
            item.get("analysis_summary"),
            item.get("content_excerpt"),
            item.get("body_excerpt"),
        ),
        "review_status": clean_text(item.get("review_status")),
    }


def summarize_failure_item(raw_item: Any) -> dict:
    item = raw_item if isinstance(raw_item, dict) else {}
    return {
        "title": clean_text(item.get("source_name") or item.get("url")),
        "url": clean_text(item.get("url")),
        "source_name": clean_text(item.get("source_name")),
        "stage": clean_text(item.get("stage")),
        "error": truncate_text(clean_text(item.get("error")), 260),
        "failure_attribution": clean_text(item.get("failure_attribution")),
        "occurred_at": clean_text(item.get("occurred_at")),
    }


def _legacy_build_progress_summary(log_lines: list[str]) -> dict:
    events = [line for line in log_lines if is_progress_event(line)]
    completed_sources = sum(1 for line in events if "完成：" in line)
    extracted_items = 0
    for line in events:
        match = re.search(r"提取\s+(\d+)\s+条", line)
        if match:
            extracted_items += int(match.group(1))
    recent_events = events[-30:]
    return {
        "total_log_lines": len(log_lines),
        "event_count": len(events),
        "completed_sources": completed_sources,
        "extracted_items": extracted_items,
        "latest_event": recent_events[-1] if recent_events else "",
        "recent_events": recent_events,
    }


def is_progress_event(line: str) -> bool:
    return any(keyword in line for keyword in PROGRESS_EVENT_KEYWORDS)


def build_progress_summary(log_lines: list[str], job: dict | None = None, now: datetime | None = None) -> dict:
    job = job or {}
    current_time = now or datetime.now()
    events = [line for line in log_lines if is_progress_event(line)]
    completed_sources = sum(1 for line in events if "完成：" in line or "completed:" in line.lower())
    extracted_items = 0
    for line in events:
        match = re.search(r"(?:提取|extracted)\s+(\d+)\s+(?:条|items?)", line, re.I)
        if match:
            extracted_items += int(match.group(1))
    recent_events = events[-30:]
    percent = estimate_progress_percent(events, job, current_time)
    elapsed_seconds = calculate_elapsed_seconds(job, current_time)
    remaining_seconds = estimate_remaining_seconds(percent, elapsed_seconds, job)
    return {
        "total_log_lines": len(log_lines),
        "event_count": len(events),
        "completed_sources": completed_sources,
        "extracted_items": extracted_items,
        "latest_event": recent_events[-1] if recent_events else "",
        "recent_events": recent_events,
        "percent": percent,
        "elapsed_seconds": elapsed_seconds,
        "remaining_seconds": remaining_seconds,
        "stage_label": build_stage_label(recent_events, job),
    }


def estimate_progress_percent(events: list[str], job: dict, now: datetime | None = None) -> int:
    status = str(job.get("status") or "")
    if status in {"success", "failed"}:
        return 100
    if status != "running":
        return 0
    kind = str(job.get("kind") or "")
    if kind == "wechat_login":
        return 50 if events else 20
    if kind == "generate_brief":
        joined = "\n".join(events).lower()
        if "repair started" in joined or "--repair-only" in joined:
            return 82
        if "wrote manual summary" in joined:
            return 66
        if "calling large model" in joined:
            return 38
        if "candidate bundle" in joined:
            return 18
        return 8
    if kind == "crawl":
        elapsed_seconds = calculate_elapsed_seconds(job, now or datetime.now())
        if elapsed_seconds <= 0:
            return 5
        return min(CRAWL_RUNNING_MAX_PERCENT, max(5, int(elapsed_seconds * 100 / CRAWL_ESTIMATED_SECONDS)))
    completed_sources = sum(1 for line in events if "完成：" in line or "completed:" in line.lower())
    has_cache_or_export = any(
        (
            "写入" in line
            or "导出" in line
            or "生成" in line
            or "wrote" in line.lower()
            or "exported" in line.lower()
            or "generated" in line.lower()
        )
        for line in events
    )
    if has_cache_or_export:
        return min(94, 72 + completed_sources)
    if completed_sources:
        return min(72, 18 + completed_sources * 3)
    if events:
        return 12
    return 5


def calculate_elapsed_seconds(job: dict, now: datetime) -> int:
    started_at = clean_text(job.get("started_at"))
    if not started_at:
        return 0
    try:
        started = datetime.fromisoformat(started_at)
    except ValueError:
        return 0
    return max(0, int((now - started).total_seconds()))


def estimate_remaining_seconds(percent: int, elapsed_seconds: int, job: dict) -> int | None:
    if str(job.get("status") or "") != "running":
        return 0
    if str(job.get("kind") or "") == "crawl":
        return max(0, CRAWL_ESTIMATED_SECONDS - elapsed_seconds)
    if percent <= 0 or elapsed_seconds <= 0:
        return None
    capped_percent = min(98, max(1, percent))
    estimate = int(elapsed_seconds * (100 - capped_percent) / capped_percent)
    return max(1, estimate)


def build_stage_label(events: list[str], job: dict) -> str:
    if events:
        return events[-1]
    kind = str(job.get("kind") or "")
    if kind == "generate_brief":
        return "waiting to generate brief"
    if kind == "wechat_login":
        return "waiting for WeChat login"
    if kind == "crawl":
        return "waiting for crawler output"
    return ""


def int_or_zero(value: Any) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return 0


def clean_text(value: Any) -> str:
    text = "" if value is None else str(value)
    return re.sub(r"\s+", " ", text).strip()


def truncate_text(text: str, limit: int) -> str:
    return text if len(text) <= limit else text[: limit - 1].rstrip() + "…"


def first_non_empty(*values: Any) -> str:
    for value in values:
        text = clean_text(value)
        if text:
            return truncate_text(text, 360)
    return ""


def normalize_topics(value: Any) -> list[str]:
    if isinstance(value, list):
        return [clean_text(topic) for topic in value if clean_text(topic)][:6]
    text = clean_text(value)
    return [text] if text else []


def safe_relative_path(path: Path, root: Path) -> str:
    try:
        return path.relative_to(root).as_posix()
    except ValueError:
        return path.name


def resolve_download_path(output_root: Path, requested_path: str) -> Path:
    decoded = unquote(requested_path).replace("\\", "/")
    candidate = (output_root / decoded).resolve()
    root = output_root.resolve()
    try:
        candidate.relative_to(root)
    except ValueError as exc:
        raise ValueError("download path outside output root") from exc
    if not candidate.is_file() or candidate.suffix.lower() not in REPORT_SUFFIXES:
        raise ValueError("download path is not an allowed report file")
    return candidate


def content_disposition_attachment(filename: str) -> str:
    ascii_filename = re.sub(r"[^A-Za-z0-9._-]+", "_", filename).strip("_") or "download"
    return f"attachment; filename=\"{ascii_filename}\"; filename*=UTF-8''{quote(filename)}"


def open_local_file(file_path: Path) -> None:
    resolved = file_path.resolve()
    if sys.platform.startswith("win"):
        os.startfile(str(resolved))  # type: ignore[attr-defined]
        return
    if sys.platform == "darwin":
        subprocess.Popen(["open", str(resolved)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return
    subprocess.Popen(["xdg-open", str(resolved)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def parse_date(value: str | None) -> date:
    if value:
        return datetime.strptime(value, "%Y-%m-%d").date()
    return datetime.now().date()


def parse_int_param(params: dict[str, list[str]], key: str, default: int) -> int:
    try:
        return int(params.get(key, [str(default)])[0])
    except (TypeError, ValueError):
        return default


def create_server(host: str, port: int, state: AppState) -> ThreadingHTTPServer:
    handler_class = make_handler(state)
    return ThreadingHTTPServer((host, port), handler_class)


def create_server_with_fallback(
    host: str,
    start_port: int,
    state: AppState,
    max_attempts: int = 25,
) -> ThreadingHTTPServer:
    last_error: OSError | None = None
    for offset in range(max_attempts):
        port = start_port + offset if start_port else 0
        if port and is_tcp_port_open(host, port):
            continue
        try:
            return create_server(host, port, state)
        except OSError as exc:
            last_error = exc
            continue
    if last_error is not None:
        raise last_error
    raise OSError("no ports attempted")


def is_tcp_port_open(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
        probe.settimeout(0.25)
        return probe.connect_ex((host, port)) == 0


def make_handler(state: AppState) -> type[SimpleHTTPRequestHandler]:
    class LocalPwaHandler(SimpleHTTPRequestHandler):
        server_version = "PolicyPwaServer/1.0"

        def log_message(self, format: str, *args: object) -> None:
            return

        def do_GET(self) -> None:
            parsed = urlparse(self.path)
            if parsed.path == "/api/status":
                self.write_json(state.snapshot())
                return
            if parsed.path == "/api/files":
                self.write_json({"outputs": list_output_files(state.paths.output_root)})
                return
            if parsed.path == "/api/items":
                self.handle_items(parsed.query)
                return
            if parsed.path == "/api/download":
                self.handle_download(parsed.query)
                return
            if parsed.path == "/api/open-file":
                self.handle_open_file(parsed.query)
                return
            self.serve_static(parsed.path)

        def do_POST(self) -> None:
            parsed = urlparse(self.path)
            if parsed.path == "/api/run":
                payload = self.read_json_body()
                as_of = parse_date(str(payload.get("as_of") or payload.get("asOf") or ""))
                self.write_json(state.start_crawl(as_of))
                return
            if parsed.path == "/api/wechat-login":
                self.write_json(state.start_wechat_login())
                return
            if parsed.path == "/api/generate-brief":
                payload = self.read_json_body()
                as_of = parse_date(str(payload.get("as_of") or payload.get("asOf") or ""))
                result = state.start_generate_brief(
                    as_of=as_of,
                    api_key=str(payload.get("api_key") or payload.get("apiKey") or ""),
                    api_base=str(payload.get("api_base") or payload.get("apiBase") or DEFAULT_LLM_API_BASE),
                    model=str(payload.get("model") or DEFAULT_LLM_MODEL),
                )
                status = HTTPStatus.OK if result.get("started") or "job" in result else HTTPStatus.BAD_REQUEST
                self.write_json(result, status=status)
                return
            self.send_error(HTTPStatus.NOT_FOUND)

        def read_json_body(self) -> dict:
            length = int(self.headers.get("Content-Length", "0") or "0")
            if length <= 0:
                return {}
            raw = self.rfile.read(length).decode("utf-8")
            return json.loads(raw) if raw else {}

        def write_json(self, payload: dict, status: HTTPStatus = HTTPStatus.OK) -> None:
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def handle_download(self, query: str) -> None:
            params = parse_qs(query)
            requested = params.get("path", [""])[0]
            try:
                file_path = resolve_download_path(state.paths.output_root, requested)
            except ValueError:
                self.send_error(HTTPStatus.NOT_FOUND)
                return
            content_type = mimetypes.guess_type(file_path.name)[0] or "application/octet-stream"
            body = file_path.read_bytes()
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Content-Disposition", content_disposition_attachment(file_path.name))
            self.end_headers()
            self.wfile.write(body)

        def handle_items(self, query: str) -> None:
            params = parse_qs(query)
            section = params.get("section", ["policy_items"])[0]
            page = parse_int_param(params, "page", 1)
            page_size = parse_int_param(params, "page_size", ITEMS_PAGE_SIZE)
            search_query = params.get("q", [""])[0]
            self.write_json(build_items_page(state.paths, section, page, page_size, search_query))

        def handle_open_file(self, query: str) -> None:
            params = parse_qs(query)
            requested = params.get("path", [""])[0]
            try:
                self.write_json(state.open_file(requested))
            except Exception as exc:
                self.write_json({"opened": False, "error": str(exc)}, status=HTTPStatus.BAD_REQUEST)

        def serve_static(self, request_path: str) -> None:
            relative = "index.html" if request_path in {"", "/"} else request_path.lstrip("/")
            if relative == "app":
                relative = "index.html"
            candidate = (state.paths.pwa_dir / relative).resolve()
            root = state.paths.pwa_dir.resolve()
            try:
                candidate.relative_to(root)
            except ValueError:
                self.send_error(HTTPStatus.NOT_FOUND)
                return
            if not candidate.is_file():
                self.send_error(HTTPStatus.NOT_FOUND)
                return
            content_type = mimetypes.guess_type(candidate.name)[0] or "application/octet-stream"
            if candidate.name.endswith(".js"):
                content_type = "application/javascript"
            body = candidate.read_bytes()
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

    return LocalPwaHandler


def parse_args(argv: Iterable[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Run the portable local policy crawler PWA.")
    parser.add_argument("--host", default=HOST)
    parser.add_argument("--port", type=int, default=PORT)
    parser.add_argument("--workspace", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--no-open", action="store_true")
    return parser.parse_args(list(argv) if argv is not None else None)


def main(argv: Iterable[str] | None = None) -> int:
    args = parse_args(argv)
    paths = resolve_paths(args.workspace)
    paths.output_root.mkdir(parents=True, exist_ok=True)
    paths.cookie_dir.mkdir(parents=True, exist_ok=True)
    state = AppState(paths=paths)
    server = create_server_with_fallback(args.host, args.port, state)
    url = f"http://{args.host}:{server.server_address[1]}/"
    print(f"Policy crawler PWA running at {url}", flush=True)
    if not args.no_open:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
