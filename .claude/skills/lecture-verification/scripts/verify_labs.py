"""계약(contract.json)에 적힌 환경 준비 명령과 실습 검증 명령을 깨끗한 복사본에서 실제로 실행한다.

사용법:
    python verify_labs.py --contract _workspace/slug/01_designer_contract.json --repo lectures/slug \
        [--out report.json] [--only L1,L2] [--timeout 300] [--in-place] [--keep]

왜 복사본인가: 작성자의 작업 폴더에는 이미 설치된 패키지나 생성된 파일이 남아 있어서, 수강생이 처음
받았을 때 실패하는 문제를 가린다. 저장소를 임시 폴더로 복사하고(.git, .venv, node_modules 등 제외)
거기서 README와 같은 순서로 실행한다.

파이썬 런타임이면 복사본 안에 가상환경을 만들고 PATH 맨 앞에 넣는다. 그래서 계약의 명령은
`python …`, `pip …`처럼 활성화 없이 쓴 그대로 실행된다. setup 명령 중 가상환경을 만들거나 활성화하는
줄은 이 스크립트가 대신했으므로 건너뛴다.

실습의 requires(환경 변수 이름 또는 실행 파일 이름)가 없으면 그 실습은 '건너뜀'으로 기록한다.
건너뛴 실습은 통과가 아니다.

종료 코드: 0 모두 통과, 1 실패 있음, 4 실패는 없지만 건너뛴 실습 있음.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

SKIP = shutil.ignore_patterns(".git", ".venv", "venv", "node_modules", "__pycache__", ".pytest_cache",
                              "*.pyc", "dist", "build", "target")
VENV_LINE = re.compile(r"(-m\s+venv\b|virtualenv\b|activate\b|conda\s+(create|activate)\b)")


def run(cmd, cwd, env, timeout):
    started = time.time()
    try:
        res = subprocess.run(cmd, cwd=cwd, env=env, shell=True, capture_output=True, timeout=timeout)
        code = res.returncode
        out = (res.stdout + b"\n" + res.stderr).decode("utf-8", errors="replace")
    except subprocess.TimeoutExpired as exc:
        code = -1
        out = ((exc.stdout or b"") + b"\n" + (exc.stderr or b"")).decode("utf-8", errors="replace")
        out += f"\n[시간 초과 {timeout}초]"
    return {"cmd": cmd, "exit": code, "seconds": round(time.time() - started, 1),
            "output_tail": out.strip()[-1500:]}


def missing_requirements(requires, env):
    lacking = []
    for item in requires or []:
        if re.fullmatch(r"[A-Z][A-Z0-9_]+", item):
            if not env.get(item):
                lacking.append(f"환경 변수 {item}")
        elif not shutil.which(item, path=env.get("PATH")):
            lacking.append(f"실행 파일 {item}")
    return lacking


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--contract", required=True)
    ap.add_argument("--repo", required=True)
    ap.add_argument("--out")
    ap.add_argument("--only", help="쉼표로 나눈 실습 id")
    ap.add_argument("--timeout", type=int, default=300)
    ap.add_argument("--in-place", action="store_true", help="복사하지 않고 저장소에서 바로 실행(빠른 확인용)")
    ap.add_argument("--keep", action="store_true", help="임시 복사본을 지우지 않는다")
    args = ap.parse_args()
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")

    contract = json.loads(Path(args.contract).read_text(encoding="utf-8"))
    env_spec = contract.get("environment", {})
    only = set(args.only.split(",")) if args.only else None
    repo = Path(args.repo).resolve()
    tmp = None
    if args.in_place:
        work = repo
    else:
        tmp = Path(tempfile.mkdtemp(prefix="labverify_"))
        work = tmp / repo.name
        shutil.copytree(repo, work, ignore=SKIP)

    env = dict(os.environ, PYTHONUTF8="1", PYTHONIOENCODING="utf-8", PIP_DISABLE_PIP_VERSION_CHECK="1",
               CI="1")
    report = {"mode": "in-place" if args.in_place else "clean-copy", "setup": [], "labs": []}
    setup_ok = True
    try:
        runtime = str(env_spec.get("runtime", "")).lower()
        if runtime.startswith("python") and not args.in_place:
            venv = work / ".venv"
            step = run(f'"{sys.executable}" -m venv "{venv}"', work, env, args.timeout)
            step["note"] = "검증용 가상환경(스크립트가 생성)"
            report["setup"].append(step)
            bin_dir = venv / ("Scripts" if os.name == "nt" else "bin")
            env["PATH"] = str(bin_dir) + os.pathsep + env["PATH"]
            env["VIRTUAL_ENV"] = str(venv)
            setup_ok = step["exit"] == 0
        for cmd in env_spec.get("setup", []):
            if not setup_ok:
                break
            if runtime.startswith("python") and VENV_LINE.search(cmd):
                report["setup"].append({"cmd": cmd, "exit": None, "note": "가상환경 줄 — 스크립트가 대신 처리"})
                continue
            lacking = missing_requirements(env_spec.get("requires"), env)
            if lacking:
                report["setup"].append({"cmd": cmd, "exit": None, "note": f"건너뜀: {lacking} 없음"})
                setup_ok = False
                report["setup_blocked"] = lacking
                break
            step = run(cmd, work, env, max(args.timeout, 900))
            report["setup"].append(step)
            setup_ok = step["exit"] == 0

        for lab in contract.get("labs", []):
            if only and lab["id"] not in only:
                continue
            entry = {"id": lab["id"], "title": lab.get("title"), "dir": lab.get("dir"), "steps": []}
            lacking = missing_requirements(lab.get("requires"), env)
            if not setup_ok:
                entry["status"] = "blocked"
                entry["reason"] = "환경 준비 단계가 실패했거나 막혔다"
            elif lacking:
                entry["status"] = "skipped"
                entry["reason"] = f"필요 조건 없음: {lacking}"
            else:
                entry["status"] = "passed"
                for cmd in lab.get("verify") or lab.get("run") or []:
                    step = run(cmd, work, env, args.timeout)
                    entry["steps"].append(step)
                    if step["exit"] != 0:
                        entry["status"] = "failed"
                        break
                expected = lab.get("expected_contains")
                if entry["status"] == "passed" and expected:
                    joined = "\n".join(s["output_tail"] for s in entry["steps"])
                    absent = [x for x in ([expected] if isinstance(expected, str) else expected)
                              if x not in joined]
                    if absent:
                        entry["status"] = "failed"
                        entry["reason"] = f"출력에 기대 문자열이 없다: {absent}"
            report["labs"].append(entry)
    finally:
        if tmp and not args.keep:
            shutil.rmtree(tmp, ignore_errors=True)
        elif tmp:
            report["kept_copy"] = str(work)

    statuses = [l["status"] for l in report["labs"]]
    report["summary"] = {s: statuses.count(s) for s in ("passed", "failed", "skipped", "blocked")}
    report["ok"] = bool(statuses) and all(s == "passed" for s in statuses)
    out = json.dumps(report, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).write_text(out, encoding="utf-8")
    print(out)
    if "failed" in statuses or "blocked" in statuses or not statuses:
        return 1
    return 4 if "skipped" in statuses else 0


if __name__ == "__main__":
    sys.exit(main())
