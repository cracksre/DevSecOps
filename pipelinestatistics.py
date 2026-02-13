"""
Azure DevOps Pipeline Statistics Tool.

Connects to Azure DevOps REST API to retrieve pipeline run details,
including stages, jobs, agent assignments, queue times, and
execution durations. Results are displayed in a tabular format.

Usage:
    The script will prompt for the organisation URL, project name,
    Personal Access Token, pipeline ID, and run ID at runtime.

    python pipelinestatistics.py
"""

import getpass
import os
import re
import sys
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Tuple

import requests
import urllib3
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from requests.auth import HTTPBasicAuth

# Suppress SSL warnings – corporate proxy performs SSL inspection
# and re-signs certificates with an internal CA not in Python's
# trust store.  In production, prefer installing the corporate
# root CA into the Python certifi bundle instead.
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
API_VERSION = "7.0"
DATETIME_FORMAT = "%Y-%m-%dT%H:%M:%S.%fZ"
DISPLAY_TIME_FORMAT = "%Y-%m-%d %H:%M:%S"
SEPARATOR_THIN = "-"
SEPARATOR_THICK = "="

# SSL verification disabled because the corporate network performs
# TLS inspection (proxy re-signs certificates with an internal CA).
# TODO: Replace with the path to your corporate CA bundle for a
#       more secure setup, e.g.  SSL_VERIFY = "path/to/ca-bundle.crt"
SSL_VERIFY = False


# ---------------------------------------------------------------------------
# Helpers – Azure DevOps REST calls
# ---------------------------------------------------------------------------
# Module-level PAT – set once during interactive setup in main()
_PAT: str = ""


def _set_pat(pat: str) -> None:
    """Store the Personal Access Token for subsequent API calls.

    Parameters:
        pat (str): A valid Azure DevOps PAT.
    """
    global _PAT  # noqa: PLW0603
    _PAT = pat


def _get_auth() -> HTTPBasicAuth:
    """Return HTTP Basic auth using the stored PAT.

    Returns:
        HTTPBasicAuth: Auth object for requests.

    Raises:
        SystemExit: If the PAT has not been configured.
    """
    if not _PAT:
        print("ERROR: PAT not configured. Run main() first.")
        sys.exit(1)
    return HTTPBasicAuth("", _PAT)


# Module-level URLs – set once during interactive setup in main()
_ORG_URL: str = ""   # e.g. https://dev.azure.com/marathonpetroleum
_BASE_URL: str = ""  # e.g. https://dev.azure.com/marathonpetroleum/Refining/_apis


def _set_base_url(org_name: str, project: str) -> None:
    """Set the module-level org and project API URLs.

    Constructs the standard Azure DevOps Services URLs from
    the organisation name and project.

    Parameters:
        org_name (str): Azure DevOps organisation name
            (e.g. 'marathonpetroleum') or full org URL.
        project (str): Azure DevOps project name.
    """
    global _ORG_URL, _BASE_URL  # noqa: PLW0603
    # Allow the user to paste a full URL or just the org name
    org_name = org_name.strip().rstrip("/")
    if org_name.startswith("http://") or org_name.startswith("https://"):
        _ORG_URL = org_name
    else:
        _ORG_URL = f"https://dev.azure.com/{org_name}"
    _BASE_URL = f"{_ORG_URL}/{project}/_apis"


def _get_org_url() -> str:
    """Return the organisation-level URL.

    Returns:
        str: Organisation URL (e.g. https://dev.azure.com/marathonpetroleum).
    """
    if not _ORG_URL:
        print("ERROR: Org URL not configured. Run main() first.")
        sys.exit(1)
    return _ORG_URL


def _get_base_url() -> str:
    """Return the previously configured base API URL.

    Returns:
        str: Base URL for the Azure DevOps REST API.

    Raises:
        SystemExit: If the URL has not been configured.
    """
    if not _BASE_URL:
        print("ERROR: Base URL not configured. Run main() first.")
        sys.exit(1)
    return _BASE_URL


def _verify_connection() -> None:
    """Verify network connectivity and authentication to Azure DevOps.

    Performs two checks:
      1. Org-level: GET {org}/_apis/projects  (validates PAT + org)
      2. Project-level: GET {org}/{project}/_apis/build/builds?$top=1
         (validates the project name and Build API access)

    Raises:
        SystemExit: If any check fails.
    """
    # --- Step 1: org-level connectivity + PAT validation ---
    org_api_url = f"{_get_org_url()}/_apis/projects"
    params_org = {"api-version": API_VERSION, "$top": "1"}
    try:
        resp = requests.get(
            org_api_url,
            auth=_get_auth(),
            params=params_org,
            verify=SSL_VERIFY,
            timeout=30,
        )
        if resp.status_code == 401:
            print("✘  Authentication failed.")
            print(
                "  The PAT may be invalid, expired, or lack "
                "the required scopes (Build – Read).\n"
                f"  URL tested: {org_api_url}"
            )
            sys.exit(1)
        if resp.status_code == 404:
            print("✘  Organisation not found.")
            print(
                f"  URL tested: {org_api_url}\n"
                "  Double-check the organisation name."
            )
            sys.exit(1)
        resp.raise_for_status()
    except requests.exceptions.ConnectionError as exc:
        print("✘  Connection failed.")
        print(
            f"  URL attempted: {org_api_url}\n"
            f"  Detail       : {exc}\n\n"
            "  Possible causes:\n"
            "    • No network access to dev.azure.com\n"
            "    • Corporate proxy / firewall blocking the request\n"
            "    • Incorrect organisation name"
        )
        sys.exit(1)
    except requests.exceptions.Timeout:
        print(f"✘  Connection to {org_api_url} timed out.")
        sys.exit(1)
    except requests.exceptions.HTTPError as exc:
        print(
            f"✘  Unexpected HTTP {exc.response.status_code}\n"
            f"  URL : {org_api_url}\n"
            f"  Body: {exc.response.text[:500]}"
        )
        sys.exit(1)

    print("✔  Org OK.", end="  ")

    # --- Step 2: project-level Build API validation ---
    build_api_url = f"{_get_base_url()}/build/builds"
    params_build = {"api-version": API_VERSION, "$top": "1"}
    try:
        resp = requests.get(
            build_api_url,
            auth=_get_auth(),
            params=params_build,
            verify=SSL_VERIFY,
            timeout=30,
        )
        if resp.status_code == 404:
            print("✘  Project not found.")
            print(
                f"  URL tested: {build_api_url}\n"
                "  Double-check the project name."
            )
            sys.exit(1)
        resp.raise_for_status()
    except requests.exceptions.ConnectionError as exc:
        print(
            f"✘  Project-level connection failed.\n"
            f"  URL : {build_api_url}\n"
            f"  Detail: {exc}"
        )
        sys.exit(1)
    except requests.exceptions.Timeout:
        print(f"✘  Connection to {build_api_url} timed out.")
        sys.exit(1)
    except requests.exceptions.HTTPError as exc:
        print(
            f"✘  Project check failed – HTTP {exc.response.status_code}\n"
            f"  URL : {build_api_url}\n"
            f"  Body: {exc.response.text[:500]}"
        )
        sys.exit(1)

    print("✔  Project + Build API OK.")


def _api_get(url: str, params: Optional[Dict[str, str]] = None) -> Any:
    """Perform a GET request against the Azure DevOps REST API.

    Parameters:
        url (str): Full API URL.
        params (Optional[Dict[str, str]]): Query-string parameters.

    Returns:
        Any: Parsed JSON response.

    Raises:
        SystemExit: On HTTP errors.
    """
    try:
        response = requests.get(
            url,
            auth=_get_auth(),
            params=params,
            verify=SSL_VERIFY,
            timeout=30,
        )
        response.raise_for_status()

        # Guard against non-JSON responses (e.g. HTML sign-in page
        # returned by the corporate proxy or Azure DevOps when the
        # PAT lacks the right scope).
        content_type = response.headers.get("Content-Type", "")
        if "json" not in content_type:
            print(
                f"ERROR: Expected JSON but received "
                f"'{content_type}'.\n"
                f"  URL : {url}\n"
                f"  Body (first 500 chars):\n"
                f"  {response.text[:500]}\n\n"
                f"  This usually means:\n"
                f"    • The PAT is invalid or expired\n"
                f"    • A proxy/SSO page intercepted the request\n"
                f"    • The URL is incorrect"
            )
            sys.exit(1)

        try:
            return response.json()
        except requests.exceptions.JSONDecodeError:
            print(
                f"ERROR: Failed to parse JSON response.\n"
                f"  URL : {url}\n"
                f"  Status : {response.status_code}\n"
                f"  Body (first 500 chars):\n"
                f"  {response.text[:500]}\n\n"
                f"  This usually means the server returned an "
                f"unexpected page (sign-in, proxy block, etc.)."
            )
            sys.exit(1)

    except requests.exceptions.HTTPError as exc:
        print(
            f"HTTP Error: {exc.response.status_code}\n"
            f"  URL : {url}\n"
            f"  Body: {exc.response.text[:500]}"
        )
        sys.exit(1)
    except requests.exceptions.ConnectionError as exc:
        print(
            f"ERROR: Unable to connect to Azure DevOps.\n"
            f"  URL attempted: {url}\n"
            f"  Detail       : {exc}\n\n"
            f"Verify the organisation name / URL and that "
            f"you have network access to dev.azure.com."
        )
        sys.exit(1)
    except requests.exceptions.Timeout:
        print(f"ERROR: Request to {url} timed out.")
        sys.exit(1)


# ---------------------------------------------------------------------------
# Data retrieval
# ---------------------------------------------------------------------------
def get_pipeline_runs(
    pipeline_id: int,
    top: int = 5,
) -> List[Dict[str, Any]]:
    """Fetch the most recent builds for a given pipeline definition.

    Parameters:
        pipeline_id (int): The Azure DevOps pipeline (definition) ID.
        top (int): Maximum number of runs to retrieve.

    Returns:
        List[Dict[str, Any]]: List of build records.
    """
    base = _get_base_url()
    url = f"{base}/build/builds"
    params = {
        "definitions": str(pipeline_id),
        "$top": str(top),
        "api-version": API_VERSION,
    }
    data = _api_get(url, params)
    return data.get("value", [])


def get_single_build(
    pipeline_id: int,
    run_id: int,
) -> Dict[str, Any]:
    """Fetch a single build by its run (build) ID.

    Validates that the build belongs to the specified pipeline.

    Parameters:
        pipeline_id (int): The expected pipeline (definition) ID.
        run_id (int): The build / run ID.

    Returns:
        Dict[str, Any]: The build record.

    Raises:
        SystemExit: If the build is not found or belongs to a
            different pipeline.
    """
    base = _get_base_url()
    url = f"{base}/build/builds/{run_id}"
    params = {"api-version": API_VERSION}
    build = _api_get(url, params)

    # Validate pipeline ownership
    actual_def_id = build.get("definition", {}).get("id")
    if actual_def_id is not None and actual_def_id != pipeline_id:
        print(
            f"ERROR: Run {run_id} belongs to pipeline "
            f"{actual_def_id}, not {pipeline_id}."
        )
        sys.exit(1)

    return build


def get_build_timeline(build_id: int) -> List[Dict[str, Any]]:
    """Fetch the timeline (stages / jobs / tasks) for a build.

    Parameters:
        build_id (int): The build ID.

    Returns:
        List[Dict[str, Any]]: List of timeline records.
    """
    base = _get_base_url()
    url = f"{base}/build/builds/{build_id}/timeline"
    params = {"api-version": API_VERSION}
    data = _api_get(url, params)
    return data.get("records", [])


def _api_get_optional(
    url: str, params: Optional[Dict[str, str]] = None,
) -> Optional[Any]:
    """Perform a GET request, returning None on any error.

    Unlike :func:`_api_get`, this does **not** exit the process on
    failure.  It is used for optional / enrichment API calls where
    failure is acceptable (e.g. the caller's PAT may lack the
    required scope).

    Parameters:
        url (str): Full API URL.
        params (Optional[Dict[str, str]]): Query-string parameters.

    Returns:
        Optional[Any]: Parsed JSON response, or None on failure.
    """
    try:
        response = requests.get(
            url,
            auth=_get_auth(),
            params=params,
            verify=SSL_VERIFY,
            timeout=30,
        )
        if response.status_code != 200:
            return None
        content_type = response.headers.get("Content-Type", "")
        if "json" not in content_type:
            return None
        return response.json()
    except (requests.exceptions.RequestException, ValueError):
        return None


def get_pool_job_requests(
    pool_id: int,
    completed_count: int = 50,
) -> Optional[List[Dict[str, Any]]]:
    """Fetch recent job requests for an agent pool.

    Uses the Distributed Task API at the **organisation** level::

        GET {org}/_apis/distributedtask/pools/{poolId}/jobrequests

    Parameters:
        pool_id (int): The agent pool ID (from ``build.queue.pool.id``).
        completed_count (int): Maximum number of completed requests
            to include in the response.

    Returns:
        Optional[List[Dict[str, Any]]]: Job request records, or
            None if the API is not accessible (e.g. insufficient
            PAT scope).
    """
    url = (
        f"{_get_org_url()}/_apis/distributedtask/pools"
        f"/{pool_id}/jobrequests"
    )
    params = {
        "api-version": API_VERSION,
        "completedRequestCount": str(completed_count),
    }
    data = _api_get_optional(url, params)
    if data is None:
        return None
    return data.get("value", [])


def _analyse_agent_contention(
    agent_name: str,
    wait_start: datetime,
    wait_end: datetime,
    pool_requests: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Determine pool queue depth and blocking job during a wait.

    Examines the pool-level job requests to answer two questions
    at the moment the job was enqueued (*wait_start*):

    1. **Queue depth** – how many other requests were sitting in
       the pool queue (queued but not yet assigned to an agent).
    2. **Blocking job elapsed** – how long the job currently
       running on the *same* agent had already been executing.

    Parameters:
        agent_name (str): Name of the agent assigned to the job.
        wait_start (datetime): When the job entered the queue.
        wait_end (datetime): When the agent started executing.
        pool_requests (List[Dict[str, Any]]): Job request records
            from :func:`get_pool_job_requests`.

    Returns:
        Dict with keys:
            queued_count (int): Requests queued in the pool at
                *wait_start*.
            blocking_job_elapsed (Optional[float]): Seconds the
                blocking job had been running on the agent at
                *wait_start*, or None if not determinable.
    """
    queued_count = 0
    blocking_elapsed: Optional[float] = None

    for req in pool_requests:
        req_queue = _parse_dt(req.get("queueTime"))
        req_assign = _parse_dt(req.get("assignTime"))
        req_receive = _parse_dt(
            req.get("receiveTime") or req.get("assignTime")
        )
        req_finish = _parse_dt(req.get("finishTime"))
        reserved = req.get("reservedAgent") or {}
        req_agent = reserved.get("name", "")

        # --- Count requests queued at *wait_start* ---
        # A request was "in the queue" at time T if it had been
        # queued before T and had not yet been assigned.
        if (
            req_queue
            and req_queue <= wait_start
            and (req_assign is None or req_assign > wait_start)
        ):
            queued_count += 1

        # --- Identify the job blocking our agent ---
        # The blocking job was running on the same agent at
        # *wait_start*: it started before *wait_start* and
        # finished after *wait_start* (or is still running).
        if (
            req_agent == agent_name
            and req_receive
            and req_receive <= wait_start
            and (req_finish is None or req_finish > wait_start)
        ):
            elapsed = (wait_start - req_receive).total_seconds()
            if elapsed > 0:
                # Keep the longest-running match if multiple
                if (
                    blocking_elapsed is None
                    or elapsed > blocking_elapsed
                ):
                    blocking_elapsed = elapsed

    return {
        "queued_count": queued_count,
        "blocking_job_elapsed": blocking_elapsed,
    }


# ---------------------------------------------------------------------------
# Parsing helpers
# ---------------------------------------------------------------------------
def _parse_dt(value: Optional[str]) -> Optional[datetime]:
    """Parse an Azure DevOps ISO-8601 datetime string.

    Azure DevOps returns up to 7-digit fractional seconds
    (e.g. '2026-02-13T12:36:26.3133333Z') but Python 3.9's
    ``datetime.fromisoformat()`` only accepts 0, 3, or 6
    fractional digits.  We truncate to 6 digits before parsing.

    Parameters:
        value (Optional[str]): ISO-8601 formatted string or None.

    Returns:
        Optional[datetime]: Parsed datetime in UTC, or None.
    """
    if not value:
        return None
    try:
        # Swap trailing Z for an explicit UTC offset
        cleaned = value.replace("Z", "+00:00")
        # Truncate fractional seconds to at most 6 digits so
        # Python 3.9's fromisoformat() can handle the value.
        cleaned = re.sub(
            r"(\.\d{6})\d+",  # match .NNNNNN + extra digits
            r"\1",             # keep only the first 6
            cleaned,
        )
        return datetime.fromisoformat(cleaned)
    except ValueError:
        return None


def _format_dt(value: Optional[datetime]) -> str:
    """Format a datetime for display.

    Parameters:
        value (Optional[datetime]): A datetime object or None.

    Returns:
        str: Formatted string or 'N/A'.
    """
    if value is None:
        return "N/A"
    return value.strftime(DISPLAY_TIME_FORMAT)


def _format_duration(seconds: Optional[float]) -> str:
    """Format a duration in seconds into a human-readable string.

    Parameters:
        seconds (Optional[float]): Duration in seconds, or None.

    Returns:
        str: Formatted duration (e.g. '2m 34s') or 'N/A'.
    """
    if seconds is None:
        return "N/A"
    seconds = abs(seconds)
    if seconds < 60:
        return f"{seconds:.0f}s"
    minutes, secs = divmod(seconds, 60)
    if minutes < 60:
        return f"{int(minutes)}m {int(secs)}s"
    hours, minutes = divmod(minutes, 60)
    return f"{int(hours)}h {int(minutes)}m {int(secs)}s"


# ---------------------------------------------------------------------------
# Core analysis
# ---------------------------------------------------------------------------
def _build_job_record(record: Dict[str, Any]) -> Dict[str, Any]:
    """Extract timing and agent info from a timeline job record.

    Parameters:
        record (Dict[str, Any]): A single timeline record of type Job.

    Returns:
        Dict[str, Any]: Parsed job details.
    """
    start_time = _parse_dt(record.get("startTime"))
    finish_time = _parse_dt(record.get("finishTime"))

    # workerName holds the agent name that executed the job
    agent_name = record.get("workerName", "N/A") or "N/A"

    # Execution duration
    exec_seconds: Optional[float] = None
    if start_time and finish_time:
        exec_seconds = (finish_time - start_time).total_seconds()

    return {
        "name": record.get("name", "Unknown"),
        "agent": agent_name,
        "start_time": start_time,
        "finish_time": finish_time,
        "exec_seconds": exec_seconds,
        "state": record.get("state", "unknown"),
        "result": record.get("result", "unknown"),
        "record_id": record.get("id"),
        "parent_id": record.get("parentId"),
    }


def analyse_build(
    build: Dict[str, Any],
) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
    """Analyse a single build run and return structured stage/job data.

    Handles the Azure DevOps timeline hierarchy:
        Stage → Phase (YAML "job") → Job (agent execution) → Task

    The user-visible "jobs" in the Azure DevOps UI correspond to
    **Phase** records.  Each Phase typically has one child **Job**
    record that carries the actual agent name and timing.

    Parameters:
        build (Dict[str, Any]): A build record from the builds API.

    Returns:
        Tuple containing:
            - build_summary (Dict[str, Any]): High-level build info.
            - stages (List[Dict[str, Any]]): List of stage dicts,
              each containing a 'jobs' key with parsed job records.
    """
    build_id = build["id"]
    build_number = build.get("buildNumber", "N/A")
    build_status = build.get("status", "unknown")
    build_result = build.get("result", "unknown")
    build_queue_time = _parse_dt(build.get("queueTime"))
    build_start_time = _parse_dt(build.get("startTime"))
    build_finish_time = _parse_dt(build.get("finishTime"))

    # Total pipeline duration
    total_seconds: Optional[float] = None
    if build_queue_time and build_finish_time:
        total_seconds = (
            build_finish_time - build_queue_time
        ).total_seconds()

    build_summary = {
        "id": build_id,
        "number": build_number,
        "status": build_status,
        "result": build_result,
        "queue_time": build_queue_time,
        "start_time": build_start_time,
        "finish_time": build_finish_time,
        "total_seconds": total_seconds,
    }

    # Fetch timeline
    records = get_build_timeline(build_id)

    # Index records by type
    stage_records = [r for r in records if r.get("type") == "Stage"]
    phase_records = [r for r in records if r.get("type") == "Phase"]
    job_records = [r for r in records if r.get("type") == "Job"]

    # Build lookup: parentId → list of child records
    phase_by_parent: Dict[str, List[Dict[str, Any]]] = {}
    for phase in phase_records:
        pid = phase.get("parentId", "")
        phase_by_parent.setdefault(pid, []).append(phase)

    job_by_parent: Dict[str, List[Dict[str, Any]]] = {}
    for job in job_records:
        pid = job.get("parentId", "")
        job_by_parent.setdefault(pid, []).append(job)

    # Build stage structures
    stages: List[Dict[str, Any]] = []
    for stage in stage_records:
        stage_id = stage.get("id", "")
        stage_name = stage.get("name", "Unknown Stage")
        stage_start = _parse_dt(stage.get("startTime"))
        stage_finish = _parse_dt(stage.get("finishTime"))
        stage_duration: Optional[float] = None
        if stage_start and stage_finish:
            stage_duration = (
                stage_finish - stage_start
            ).total_seconds()

        # Phases under this stage (these are the YAML "jobs")
        child_phases = phase_by_parent.get(stage_id, [])

        stage_jobs: List[Dict[str, Any]] = []
        for phase in child_phases:
            phase_id = phase.get("id", "")
            phase_name = phase.get("name", "Unknown Job")

            # Find the child Job record (agent execution)
            child_jobs = job_by_parent.get(phase_id, [])

            if child_jobs:
                # Use the first (usually only) Job for timing/agent
                agent_job = child_jobs[0]
                job_start = _parse_dt(agent_job.get("startTime"))
                job_finish = _parse_dt(agent_job.get("finishTime"))
                agent_name = (
                    agent_job.get("workerName")
                    or agent_job.get("name", "N/A")
                )

                exec_seconds: Optional[float] = None
                if job_start and job_finish:
                    exec_seconds = (
                        job_finish - job_start
                    ).total_seconds()

                # Enqueue time: when the phase/stage made the
                # job available for an agent
                enqueue_time = _parse_dt(
                    phase.get("startTime")
                ) or stage_start

                wait_seconds: Optional[float] = None
                if enqueue_time and job_start:
                    wait_seconds = (
                        job_start - enqueue_time
                    ).total_seconds()
                    if wait_seconds < 0:
                        wait_seconds = 0.0

                result = (
                    agent_job.get("result")
                    or phase.get("result", "unknown")
                )
            else:
                # No child Job record – fall back to Phase timing
                job_start = _parse_dt(phase.get("startTime"))
                job_finish = _parse_dt(phase.get("finishTime"))
                agent_name = "N/A"
                exec_seconds = None
                if job_start and job_finish:
                    exec_seconds = (
                        job_finish - job_start
                    ).total_seconds()
                enqueue_time = stage_start
                wait_seconds = None
                if enqueue_time and job_start:
                    wait_seconds = (
                        job_start - enqueue_time
                    ).total_seconds()
                    if wait_seconds < 0:
                        wait_seconds = 0.0
                result = phase.get("result", "unknown")

            stage_jobs.append({
                "name": phase_name,
                "agent": agent_name or "N/A",
                "start_time": job_start,
                "finish_time": job_finish,
                "exec_seconds": exec_seconds,
                "enqueue_time": enqueue_time,
                "wait_seconds": wait_seconds,
                "state": phase.get("state", "unknown"),
                "result": result,
                "record_id": phase.get("id"),
                "parent_id": phase.get("parentId"),
            })

        stages.append(
            {
                "name": stage_name,
                "state": stage.get("state", "unknown"),
                "result": stage.get("result", "unknown"),
                "start_time": stage_start,
                "finish_time": stage_finish,
                "duration_seconds": stage_duration,
                "jobs": stage_jobs,
            }
        )

    # Fallback: if no Stage records exist (flat YAML pipeline),
    # treat all Phases or Jobs as a single default stage.
    if not stage_records:
        flat_jobs: List[Dict[str, Any]] = []
        source = phase_records if phase_records else job_records
        for rec in source:
            rec_start = _parse_dt(rec.get("startTime"))
            rec_finish = _parse_dt(rec.get("finishTime"))
            exec_secs: Optional[float] = None
            if rec_start and rec_finish:
                exec_secs = (rec_finish - rec_start).total_seconds()
            enq = build_queue_time
            wait: Optional[float] = None
            if enq and rec_start:
                wait = (rec_start - enq).total_seconds()
                if wait < 0:
                    wait = 0.0
            flat_jobs.append({
                "name": rec.get("name", "Unknown"),
                "agent": rec.get("workerName", "N/A") or "N/A",
                "start_time": rec_start,
                "finish_time": rec_finish,
                "exec_seconds": exec_secs,
                "enqueue_time": enq,
                "wait_seconds": wait,
                "state": rec.get("state", "unknown"),
                "result": rec.get("result", "unknown"),
                "record_id": rec.get("id"),
                "parent_id": rec.get("parentId"),
            })
        stages.append({
            "name": "(Default Stage)",
            "state": "completed",
            "result": build_result,
            "start_time": build_start_time,
            "finish_time": build_finish_time,
            "duration_seconds": (
                (build_finish_time - build_start_time).total_seconds()
                if build_start_time and build_finish_time
                else None
            ),
            "jobs": flat_jobs,
        })

    # ------------------------------------------------------------------
    # Enrich jobs with agent-pool contention data
    # ------------------------------------------------------------------
    pool_id = (
        build.get("queue", {}).get("pool", {}).get("id")
    )
    pool_requests: Optional[List[Dict[str, Any]]] = None
    if pool_id:
        print("  Fetching agent pool job requests …")
        pool_requests = get_pool_job_requests(pool_id)
        if pool_requests is None:
            print(
                "  ⚠  Could not retrieve pool job requests "
                "(PAT may need 'Agent Pools – Read' scope)."
            )
        else:
            print(
                f"  ✔  Retrieved {len(pool_requests)} pool "
                f"job request(s)."
            )
    else:
        print(
            "  ⚠  Pool ID not found in build record; "
            "skipping contention analysis."
        )

    for stage in stages:
        for job in stage.get("jobs", []):
            wait = job.get("wait_seconds")
            if (
                wait is not None
                and wait > 0
                and pool_requests is not None
                and job.get("enqueue_time")
                and job.get("start_time")
            ):
                contention = _analyse_agent_contention(
                    agent_name=job["agent"],
                    wait_start=job["enqueue_time"],
                    wait_end=job["start_time"],
                    pool_requests=pool_requests,
                )
                job["queued_count"] = contention["queued_count"]
                job["blocking_job_elapsed"] = contention[
                    "blocking_job_elapsed"
                ]
            else:
                job["queued_count"] = None
                job["blocking_job_elapsed"] = None

    return build_summary, stages


# ---------------------------------------------------------------------------
# Display / Formatting
# ---------------------------------------------------------------------------
COL_WIDTHS = {
    "stage": 22,
    "job": 28,
    "agent": 20,
    "enqueue": 20,
    "wait": 12,
    "pool_queued": 12,
    "agent_busy": 14,
    "start": 20,
    "exec": 12,
    "result": 10,
}


def _header_line() -> str:
    """Return the column header row."""
    return (
        f"{'Stage':<{COL_WIDTHS['stage']}} "
        f"{'Job':<{COL_WIDTHS['job']}} "
        f"{'Agent':<{COL_WIDTHS['agent']}} "
        f"{'Enqueued At':<{COL_WIDTHS['enqueue']}} "
        f"{'Queue Wait':<{COL_WIDTHS['wait']}} "
        f"{'Pool Queued':<{COL_WIDTHS['pool_queued']}} "
        f"{'Agent Busy':<{COL_WIDTHS['agent_busy']}} "
        f"{'Agent Start':<{COL_WIDTHS['start']}} "
        f"{'Exec Time':<{COL_WIDTHS['exec']}} "
        f"{'Result':<{COL_WIDTHS['result']}}"
    )


def _row_line(
    stage_name: str,
    job: Dict[str, Any],
) -> str:
    """Format a single job row.

    Parameters:
        stage_name (str): The parent stage name.
        job (Dict[str, Any]): Parsed job record.

    Returns:
        str: Formatted table row.
    """
    # Contention columns: only relevant when there was a queue wait
    wait_secs = job.get("wait_seconds")
    if wait_secs and wait_secs > 0:
        pq = job.get("queued_count")
        pool_q_str = str(pq) if pq is not None else "N/A"
        be = job.get("blocking_job_elapsed")
        busy_str = _format_duration(be) if be is not None else "N/A"
    else:
        pool_q_str = "-"
        busy_str = "-"

    name = job.get("name") or "Unknown"
    agent = job.get("agent") or "N/A"
    result = job.get("result") or "N/A"

    return (
        f"{stage_name:<{COL_WIDTHS['stage']}} "
        f"{name:<{COL_WIDTHS['job']}} "
        f"{agent:<{COL_WIDTHS['agent']}} "
        f"{_format_dt(job.get('enqueue_time')):<{COL_WIDTHS['enqueue']}} "
        f"{_format_duration(job.get('wait_seconds')):<{COL_WIDTHS['wait']}} "
        f"{pool_q_str:<{COL_WIDTHS['pool_queued']}} "
        f"{busy_str:<{COL_WIDTHS['agent_busy']}} "
        f"{_format_dt(job.get('start_time')):<{COL_WIDTHS['start']}} "
        f"{_format_duration(job.get('exec_seconds')):<{COL_WIDTHS['exec']}} "
        f"{result:<{COL_WIDTHS['result']}}"
    )


def print_build_report(
    summary: Dict[str, Any],
    stages: List[Dict[str, Any]],
) -> None:
    """Print a formatted report for a single pipeline run.

    Parameters:
        summary (Dict[str, Any]): Build-level summary.
        stages (List[Dict[str, Any]]): Parsed stage/job data.
    """
    total_width = sum(COL_WIDTHS.values()) + len(COL_WIDTHS) - 1

    print(f"\n{SEPARATOR_THICK * total_width}")
    print(
        f"  Pipeline Run #{summary['number']}  "
        f"(Build ID: {summary['id']})  "
        f"Status: {summary['status']}  "
        f"Result: {summary['result']}"
    )
    print(
        f"  Queued : {_format_dt(summary['queue_time'])}   "
        f"Started: {_format_dt(summary['start_time'])}   "
        f"Finished: {_format_dt(summary['finish_time'])}   "
        f"Total: {_format_duration(summary['total_seconds'])}"
    )
    print(SEPARATOR_THICK * total_width)

    print(_header_line())
    print(SEPARATOR_THIN * total_width)

    for stage in stages:
        stage_label = stage["name"]
        jobs = stage.get("jobs", [])
        if not jobs:
            print(
                f"{stage_label:<{COL_WIDTHS['stage']}} "
                f"{'(no jobs)':<{COL_WIDTHS['job']}}"
            )
        for idx, job in enumerate(jobs):
            # Only show stage name on the first job row
            display_stage = stage_label if idx == 0 else ""
            print(_row_line(display_stage, job))

        # Stage summary
        print(
            f"  └─ Stage '{stage_label}': "
            f"{len(jobs)} job(s), "
            f"Duration: {_format_duration(stage.get('duration_seconds'))}, "
            f"Result: {stage.get('result', 'N/A')}"
        )
        print(SEPARATOR_THIN * total_width)

    print(
        f"  ► Total Pipeline Time: "
        f"{_format_duration(summary['total_seconds'])}"
    )
    print(f"{SEPARATOR_THICK * total_width}\n")


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------
EXCEL_HEADERS = [
    "Stage",
    "Job",
    "Agent",
    "Enqueued At",
    "Queue Wait",
    "Pool Queued",
    "Agent Busy For",
    "Agent Start",
    "Exec Time",
    "Result",
]


def export_to_excel(
    summary: Dict[str, Any],
    stages: List[Dict[str, Any]],
    filename: str,
) -> str:
    """Export the pipeline run report to an Excel workbook.

    Creates a formatted .xlsx file with:
      - A summary header section (pipeline info + total time)
      - A table of stages and jobs with timing columns
      - Per-stage subtotal rows

    Parameters:
        summary (Dict[str, Any]): Build-level summary.
        stages (List[Dict[str, Any]]): Parsed stage/job data.
        filename (str): Output file path (.xlsx).

    Returns:
        str: The absolute path of the written file.
    """
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = f"Run {summary['number']}"

    # -- Styles --
    header_font = Font(bold=True, size=12)
    col_header_font = Font(bold=True, color="FFFFFF", size=10)
    col_header_fill = PatternFill("solid", fgColor="4472C4")
    stage_fill = PatternFill("solid", fgColor="D9E2F3")
    stage_font = Font(bold=True, italic=True, size=10)
    thin_border = Border(
        bottom=Side(style="thin", color="AAAAAA"),
    )
    wrap_align = Alignment(wrap_text=False, vertical="center")

    # -- Summary header --
    row = 1
    sheet.merge_cells(start_row=row, start_column=1,
                      end_row=row, end_column=len(EXCEL_HEADERS))
    cell = sheet.cell(row=row, column=1,
                      value=(
                          f"Pipeline Run #{summary['number']}  "
                          f"(Build ID: {summary['id']})  "
                          f"Status: {summary['status']}  "
                          f"Result: {summary['result']}"
                      ))
    cell.font = header_font

    row = 2
    sheet.merge_cells(start_row=row, start_column=1,
                      end_row=row, end_column=len(EXCEL_HEADERS))
    cell = sheet.cell(row=row, column=1,
                      value=(
                          f"Queued: {_format_dt(summary['queue_time'])}   "
                          f"Started: {_format_dt(summary['start_time'])}   "
                          f"Finished: {_format_dt(summary['finish_time'])}   "
                          f"Total: {_format_duration(summary['total_seconds'])}"
                      ))

    # -- Column headers (row 4) --
    row = 4
    for col_idx, header in enumerate(EXCEL_HEADERS, start=1):
        cell = sheet.cell(row=row, column=col_idx, value=header)
        cell.font = col_header_font
        cell.fill = col_header_fill
        cell.alignment = wrap_align

    # -- Data rows --
    row = 5
    for stage in stages:
        stage_label = stage["name"]
        jobs = stage.get("jobs", [])

        if not jobs:
            sheet.cell(row=row, column=1, value=stage_label)
            sheet.cell(row=row, column=2, value="(no jobs)")
            row += 1
            continue

        for idx, job in enumerate(jobs):
            display_stage = stage_label if idx == 0 else ""
            sheet.cell(row=row, column=1, value=display_stage)
            sheet.cell(row=row, column=2, value=job["name"])
            sheet.cell(row=row, column=3, value=job["agent"])
            sheet.cell(
                row=row, column=4,
                value=_format_dt(job.get("enqueue_time")),
            )
            sheet.cell(
                row=row, column=5,
                value=_format_duration(job.get("wait_seconds")),
            )
            # Contention columns (only meaningful when wait > 0)
            wait_secs = job.get("wait_seconds")
            if wait_secs and wait_secs > 0:
                pq = job.get("queued_count")
                sheet.cell(
                    row=row, column=6,
                    value=pq if pq is not None else "N/A",
                )
                be = job.get("blocking_job_elapsed")
                sheet.cell(
                    row=row, column=7,
                    value=(
                        _format_duration(be) if be is not None
                        else "N/A"
                    ),
                )
            else:
                sheet.cell(row=row, column=6, value="-")
                sheet.cell(row=row, column=7, value="-")
            sheet.cell(
                row=row, column=8,
                value=_format_dt(job.get("start_time")),
            )
            sheet.cell(
                row=row, column=9,
                value=_format_duration(job.get("exec_seconds")),
            )
            sheet.cell(
                row=row, column=10,
                value=job.get("result", "N/A"),
            )
            row += 1

        # Stage subtotal row
        for col in range(1, len(EXCEL_HEADERS) + 1):
            cell = sheet.cell(row=row, column=col)
            cell.fill = stage_fill
            cell.font = stage_font
            cell.border = thin_border

        sheet.cell(
            row=row, column=1,
            value=f"  Stage '{stage_label}'",
        ).font = stage_font
        sheet.cell(
            row=row, column=2,
            value=f"{len(jobs)} job(s)",
        ).font = stage_font
        sheet.cell(
            row=row, column=9,
            value=_format_duration(stage.get("duration_seconds")),
        ).font = stage_font
        sheet.cell(
            row=row, column=10,
            value=stage.get("result", "N/A"),
        ).font = stage_font
        row += 1

    # -- Total row --
    row += 1
    sheet.cell(row=row, column=1, value="Total Pipeline Time").font = (
        Font(bold=True, size=11)
    )
    sheet.cell(
        row=row, column=9,
        value=_format_duration(summary["total_seconds"]),
    ).font = Font(bold=True, size=11)

    # -- Auto-fit column widths --
    for col_idx in range(1, len(EXCEL_HEADERS) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = len(EXCEL_HEADERS[col_idx - 1])
        for r in range(1, row + 1):
            val = sheet.cell(row=r, column=col_idx).value
            if val:
                max_len = max(max_len, len(str(val)))
        # Add a small buffer
        sheet.column_dimensions[col_letter].width = max_len + 3

    # Save with retry – if the file is locked (e.g. open in Excel),
    # append a timestamp to avoid a PermissionError.
    try:
        workbook.save(filename)
    except PermissionError:
        base, ext = os.path.splitext(filename)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        alt_filename = f"{base}_{ts}{ext}"
        print(
            f"\n  ⚠  '{os.path.basename(filename)}' is locked "
            f"(open in another program)."
        )
        print(f"  Saving as: {alt_filename}")
        workbook.save(alt_filename)
        return os.path.abspath(alt_filename)

    return os.path.abspath(filename)


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------
def _prompt_str(prompt_text: str) -> str:
    """Prompt the user for a non-empty string value.

    Keeps asking until a non-blank value is entered.

    Parameters:
        prompt_text (str): The message shown to the user.

    Returns:
        str: The validated string input.
    """
    while True:
        raw = input(prompt_text).strip()
        if raw:
            return raw
        print("  ⚠  Value cannot be empty.")


def _prompt_int(prompt_text: str) -> int:
    """Prompt the user for an integer value.

    Keeps asking until a valid integer is entered.

    Parameters:
        prompt_text (str): The message shown to the user.

    Returns:
        int: The validated integer input.
    """
    while True:
        raw = input(prompt_text).strip()
        if raw.isdigit() and int(raw) > 0:
            return int(raw)
        print("  ⚠  Please enter a valid positive integer.")


def main() -> None:
    """Main entry point for the pipeline statistics tool."""
    print("Azure DevOps Pipeline Statistics")
    print("================================\n")

    org_name = _prompt_str(
        "Enter Azure DevOps Org Name    "
        "(e.g. marathonpetroleum)       : "
    )
    project = _prompt_str("Enter Project Name             : ")
    pat = getpass.getpass("Enter Personal Access Token    : ")
    if not pat.strip():
        print("ERROR: PAT cannot be empty.")
        sys.exit(1)

    _set_base_url(org_name, project)
    _set_pat(pat.strip())

    print(f"\n  → Org URL : {_get_org_url()}")
    print(f"  → API base: {_get_base_url()}")
    print("  Verifying connectivity … ", end="")

    _verify_connection()

    print()

    pipeline_id = _prompt_int("Enter Pipeline (definition) ID : ")
    run_id = _prompt_int("Enter Run (build) ID           : ")

    print(
        f"\nFetching run {run_id} for "
        f"pipeline {pipeline_id} …"
    )

    build = get_single_build(pipeline_id, run_id)

    print("Build found. Analysing …\n")

    try:
        summary, stages = analyse_build(build)
        print_build_report(summary, stages)

        # Export to Excel on the user's Desktop
        desktop = os.path.join(
            os.path.expanduser("~"), "Desktop"
        )
        if not os.path.isdir(desktop):
            # Fallback to current directory if Desktop not found
            desktop = os.getcwd()
        excel_file = os.path.join(
            desktop,
            f"pipeline_{pipeline_id}_run_{run_id}.xlsx",
        )
        path = export_to_excel(summary, stages, excel_file)
        print(f"\n  ✔  Report exported to: {path}")

    except KeyError as exc:
        print(
            f"ERROR: Unable to analyse build {run_id} "
            f"– missing field: {exc}"
        )
        sys.exit(1)


if __name__ == "__main__":
    main()
