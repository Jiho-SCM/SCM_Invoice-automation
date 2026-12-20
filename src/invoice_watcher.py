import time
import os
import json
import subprocess
import sys
import traceback
from pathlib import Path
from datetime import datetime

try:
    import msvcrt  # Windows
    fcntl = None
except ImportError:  # pragma: no cover - Windows 외 환경(테스트용)
    msvcrt = None
    import fcntl

# ============================================================
# 설정
# ============================================================

DESKTOP = Path.home() / "Desktop"

# 자동화 코드와 로그를 보관할 폴더
# [수정 W8] 고정 경로 대신 '이 파일이 있는 폴더'를 사용합니다.
#   invoice_watcher.py와 invoice_auto.py를 같은 폴더에 두면 어디로 옮겨도 동작하며,
#   로그·처리 기록·잠금 파일도 이 폴더에 생성됩니다.
AUTOMATION_FOLDER = Path(__file__).resolve().parent

# 제조사 인보이스 및 SCM 엑셀 파일은 기존 위치를 유지합니다.
INVOICE_FOLDER = DESKTOP / "인보이스 모음"
SCM_FOLDER = DESKTOP / "컨테이너 이송"
SCM_FILE_PREFIX = "SCM_수입상품_일정"   # 운영 환경의 SCM 파일 이름 앞부분으로 바꿉니다
SCRIPT_FILE = AUTOMATION_FOLDER / "invoice_auto.py"
LOG_FILE = AUTOMATION_FOLDER / "invoice_watcher_log.txt"

CHECK_INTERVAL_SECONDS = 5
STABLE_CHECKS_REQUIRED = 3
STABLE_CHECK_INTERVAL_SECONDS = 3

# [수정 W1] 처리 기록 파일: 감시 프로그램을 껐다 켜도 처리/실패 이력을 기억합니다.
STATE_FILE = AUTOMATION_FOLDER / "invoice_watcher_state.json"

# [수정 W1] 감시 프로그램이 꺼져 있는 동안 추가된 파일을 다음 시작 때 처리할지 여부.
#   True  : 처리 기록에 없는 파일은 시작 시에도 신규로 처리 (권장, 누락 방지)
#   False : 기존 동작과 동일하게 시작 시점의 파일은 모두 건너뜀
#   ※ 처리 기록 파일이 아예 없는 첫 실행에서는 어느 경우든 기존 파일을 건너뜁니다.
PROCESS_UNSEEN_FILES_ON_START = True

# [수정 W2] 실패한 파일 자동 재시도
RETRY_INTERVAL_SECONDS = 300
MAX_AUTO_RETRIES = 3

# [수정 W9] SCM이 Excel에서 열려 있을 때(챗봇 사용 중 등) 재시도 간격.
#   이 경우는 '실패'로 세지 않고, 파일이 닫힐 때까지 계속 기다렸다가 자동 처리합니다.
SCM_LOCKED_RETRY_SECONDS = 60
SCM_LOCKED_REMINDER_SECONDS = 1800   # 대기 중임을 로그에 다시 알리는 간격(30분)
EXIT_SCM_LOCKED = 3                  # invoice_auto.py와 같은 값

# [수정 W3] 대기 시간 상한
STABLE_WAIT_TIMEOUT_SECONDS = 600     # 파일 복사 완료 대기 최대 10분
AUTOMATION_TIMEOUT_SECONDS = 1800     # invoice_auto.py 1회 실행 최대 30분

# [수정 W5] 로그 파일 크기 상한 (초과 시 날짜를 붙여 보관하고 새로 시작)
LOG_MAX_BYTES = 5 * 1024 * 1024

# [수정 W4] 감시 프로그램 중복 실행 방지 잠금 파일
WATCHER_LOCK_FILE = AUTOMATION_FOLDER / "invoice_watcher.lock"


def log(message):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {message}"
    print(line, flush=True)

    try:
        AUTOMATION_FOLDER.mkdir(parents=True, exist_ok=True)

        # [수정 W5] 로그가 너무 커지면 보관용 이름으로 바꾸고 새 파일을 시작합니다.
        if LOG_FILE.exists() and LOG_FILE.stat().st_size > LOG_MAX_BYTES:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            LOG_FILE.rename(
                LOG_FILE.with_name(f"{LOG_FILE.stem}_{stamp}{LOG_FILE.suffix}")
            )

        with open(LOG_FILE, "a", encoding="utf-8") as file:
            file.write(line + "\n")
    except Exception:
        pass


# ============================================================
# [수정 W4] 중복 실행 방지
# ============================================================

class FileLock:
    """프로세스가 비정상 종료되면 OS가 자동으로 해제하는 파일 잠금."""

    def __init__(self, path):
        self.path = Path(path)
        self.handle = None

    def try_acquire(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        handle = open(self.path, "a+")

        try:
            if msvcrt:
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            handle.close()
            return False

        self.handle = handle
        return True

    def release(self):
        if not self.handle:
            return

        try:
            if msvcrt:
                self.handle.seek(0)
                msvcrt.locking(self.handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(self.handle.fileno(), fcntl.LOCK_UN)
        except OSError:
            pass
        finally:
            self.handle.close()
            self.handle = None


# ============================================================
# [수정 W1] 처리 기록 저장/불러오기
# ============================================================

def load_state():
    """처리 기록을 불러옵니다. 파일이 없으면 None을 반환합니다."""
    if not STATE_FILE.exists():
        return None

    try:
        with open(STATE_FILE, "r", encoding="utf-8") as file:
            data = json.load(file)
        return data.get("files", {})
    except Exception as error:
        broken = STATE_FILE.with_name(
            f"{STATE_FILE.stem}_손상_{datetime.now():%Y%m%d_%H%M%S}{STATE_FILE.suffix}"
        )
        try:
            STATE_FILE.rename(broken)
        except OSError:
            pass
        log(f"처리 기록 파일을 읽지 못해 새로 시작합니다: {error}")
        return None


def save_state(files_state):
    """처리 기록을 임시 파일에 쓴 뒤 교체하여 저장 중 손상을 막습니다."""
    temp = STATE_FILE.with_name(STATE_FILE.name + ".tmp")

    try:
        with open(temp, "w", encoding="utf-8") as file:
            json.dump(
                {"version": 1, "files": files_state},
                file,
                ensure_ascii=False,
                indent=2
            )
        os.replace(temp, STATE_FILE)
    except Exception as error:
        log(f"처리 기록 저장 실패: {error}")


def signature_of(state):
    return [state[0], state[1]]


def get_xlsm_files():
    """
    반환: 파일 목록 dict. 폴더에 접근할 수 없으면 None
    [수정 W6] 폴더가 잠시 안 보일 때 빈 목록으로 처리하면 모든 파일이
              '삭제 후 재추가'로 오인되므로 None으로 구분합니다.
    """
    if not INVOICE_FOLDER.exists():
        return None

    files = {}

    try:
        candidates = list(INVOICE_FOLDER.glob("*.xlsm"))
    except OSError:
        return None

    for file in candidates:
        if file.name.startswith("~$"):
            continue

        try:
            stat = file.stat()
            files[str(file.resolve())] = (
                stat.st_size,
                stat.st_mtime_ns
            )
        except (FileNotFoundError, PermissionError):
            continue

    return files


def wait_until_file_is_stable(file_path):
    """
    파일 크기와 수정 시간이 연속으로 안정적인지 확인합니다.
    반환: "ok" / "missing" / "timeout"
    """
    previous_state = None
    stable_checks = 0
    started = time.monotonic()

    while True:
        # [수정 W3] 파일이 계속 바뀌거나 0바이트로 남아 있으면 무한 대기하지 않습니다.
        if time.monotonic() - started > STABLE_WAIT_TIMEOUT_SECONDS:
            return "timeout"

        try:
            stat = file_path.stat()
            current_state = (stat.st_size, stat.st_mtime_ns)

            if stat.st_size == 0:
                stable_checks = 0
            elif current_state == previous_state:
                stable_checks += 1
            else:
                stable_checks = 0

            if stable_checks >= STABLE_CHECKS_REQUIRED:
                try:
                    with open(file_path, "rb") as file:
                        file.read(1)
                    return "ok"
                except (PermissionError, OSError):
                    stable_checks = 0

            previous_state = current_state

        except FileNotFoundError:
            return "missing"

        time.sleep(STABLE_CHECK_INTERVAL_SECONDS)


def run_invoice_automation(invoice_file, quiet=False):
    """
    감지된 신규 인보이스 파일 한 개만 자동화 프로그램에 전달합니다.
    반환: "success" / "failed" / "scm_locked"
    quiet=True: SCM 대기 중 재시도 — 여전히 열려 있으면 로그를 남기지 않습니다.
    """
    if not SCRIPT_FILE.exists():
        log(f"오류: 자동화 파일을 찾을 수 없습니다: {SCRIPT_FILE}")
        return "failed"

    if not quiet:
        log(f"자동화 프로그램 실행: {SCRIPT_FILE}")
        log(f"처리 대상 인보이스: {invoice_file.name}")

    try:
        # 자식 Python 프로세스의 표준 출력/오류 인코딩을 UTF-8로 고정합니다.
        child_env = os.environ.copy()
        child_env["PYTHONIOENCODING"] = "utf-8"

        result = subprocess.run(
            [sys.executable, str(SCRIPT_FILE), "--invoice", str(invoice_file)],
            # invoice_auto.py의 기존 경로 설정은 바탕화면 기준입니다.
            cwd=str(DESKTOP),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            env=child_env,
            input="\n",
            # [수정 W3] 자동화 프로그램이 멈추면 감시 프로그램 전체가 멈추지 않도록 합니다.
            timeout=AUTOMATION_TIMEOUT_SECONDS
        )

        # [수정 W9] SCM이 열려 있어 저장하지 못한 경우: 대기 상태로 구분
        if result.returncode == EXIT_SCM_LOCKED:
            if not quiet:
                for line in result.stdout.splitlines():
                    if line.strip() and not line.startswith("엔터"):
                        log(f"[자동화] {line}")
            return "scm_locked"

        if quiet:
            log(f"SCM 파일이 닫혀 대기 중이던 인보이스를 처리합니다: {invoice_file.name}")

        if result.stdout:
            for line in result.stdout.splitlines():
                log(f"[자동화] {line}")

        if result.stderr:
            for line in result.stderr.splitlines():
                log(f"[오류 출력] {line}")

        if result.returncode == 0:
            log("자동화 프로그램이 종료되었습니다.")
            return "success"

        log(
            "자동화 프로그램이 오류 코드 "
            f"{result.returncode}로 종료되었습니다."
        )
        return "failed"

    except subprocess.TimeoutExpired as error:
        output = error.stdout or ""
        if isinstance(output, bytes):
            output = output.decode("utf-8", errors="replace")
        for line in output.splitlines():
            log(f"[자동화] {line}")
        log(
            f"자동화 프로그램이 {AUTOMATION_TIMEOUT_SECONDS}초 안에 끝나지 않아 "
            "강제 종료했습니다. (SCM 원본은 안전 저장 방식으로 보호됩니다.)"
        )
        return "failed"

    except Exception as error:
        log(f"자동화 실행 중 예외가 발생했습니다: {error}")
        return "failed"


# ============================================================
# [수정 W1/W2] 처리 대상 결정 및 결과 기록
# ============================================================

def record_waiting(files_state, path, signature, previous):
    """[수정 W9] SCM이 열려 있어 대기: 실패 횟수에 넣지 않고 1분 뒤 다시 시도합니다."""
    now = time.time()
    first_wait = previous is None or previous.get("status") != "waiting_scm"
    last_notice = 0 if first_wait else previous.get("last_notice", 0)

    if first_wait or now - last_notice >= SCM_LOCKED_REMINDER_SECONDS:
        log(
            f"SCM 파일이 Excel 등에서 열려 있어 대기합니다: {Path(path).name} "
            f"(파일을 닫으면 {SCM_LOCKED_RETRY_SECONDS}초 이내에 자동 처리)"
        )
        last_notice = now

    files_state[path] = {
        "signature": signature,
        "status": "waiting_scm",
        "attempts": 0 if previous is None else previous.get("attempts", 0),
        "last_attempt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "next_retry": now + SCM_LOCKED_RETRY_SECONDS,
        "last_notice": last_notice,
    }


def collect_targets(current_files, files_state, now):
    """이번 주기에 처리할 파일 목록과 사유를 반환합니다."""
    targets = []

    for path, state in current_files.items():
        record = files_state.get(path)

        if record is None:
            targets.append((path, "신규 파일"))
            continue

        if record.get("signature") != signature_of(state):
            # 같은 이름으로 덮어쓴 파일 (기존 코드에서는 감지되지 않던 경우)
            targets.append((path, "파일 내용 변경(덮어쓰기)"))
            continue

        if (
            record.get("status") == "failed"
            and record.get("next_retry", 0) <= now
        ):
            targets.append((path, f"실패 재시도 {record.get('attempts', 0)}회차 이후"))
            continue

        if (
            record.get("status") == "waiting_scm"
            and record.get("next_retry", 0) <= now
        ):
            targets.append((path, "SCM 대기 재시도"))

    return sorted(targets)


def record_result(files_state, path, signature, success, previous):
    attempts = 1 if previous is None or previous.get("signature") != signature else (
        previous.get("attempts", 0) + 1
    )
    now_text = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if success:
        files_state[path] = {
            "signature": signature,
            "status": "success",
            "attempts": attempts,
            "last_attempt": now_text,
        }
        return

    if attempts <= MAX_AUTO_RETRIES:
        files_state[path] = {
            "signature": signature,
            "status": "failed",
            "attempts": attempts,
            "last_attempt": now_text,
            "next_retry": time.time() + RETRY_INTERVAL_SECONDS,
        }
        log(
            f"처리 실패: {Path(path).name} - {RETRY_INTERVAL_SECONDS // 60}분 뒤 자동 재시도합니다. "
            f"({attempts}/{MAX_AUTO_RETRIES + 1}회 시도)"
        )
    else:
        files_state[path] = {
            "signature": signature,
            "status": "failed_final",
            "attempts": attempts,
            "last_attempt": now_text,
        }
        log(
            f"처리 실패: {Path(path).name} - 자동 재시도를 중단합니다. "
            "원인을 해결한 뒤 감시 프로그램을 다시 시작하거나 파일을 다시 넣으면 재처리됩니다."
        )


def initialize_state(current_files):
    """시작 시 처리 기록을 준비합니다."""
    files_state = load_state()

    if files_state is None:
        # 첫 실행: 기존 동작과 동일하게 현재 폴더의 파일은 처리하지 않습니다.
        files_state = {
            path: {
                "signature": signature_of(state),
                "status": "baseline",
                "attempts": 0,
                "last_attempt": "",
            }
            for path, state in current_files.items()
        }
        save_state(files_state)
        log(f"처리 기록이 없어 현재 파일 {len(files_state)}개를 기존 파일로 등록했습니다.")
        return files_state

    # 재시작 시: 실패 파일은 바로 재시도 대상으로 돌립니다.
    for record in files_state.values():
        if record.get("status") in ("failed", "failed_final", "waiting_scm"):
            record["status"] = "failed"
            record["attempts"] = 0
            record["next_retry"] = 0

    unseen = [path for path in current_files if path not in files_state]

    if unseen and not PROCESS_UNSEEN_FILES_ON_START:
        for path in unseen:
            files_state[path] = {
                "signature": signature_of(current_files[path]),
                "status": "baseline",
                "attempts": 0,
                "last_attempt": "",
            }
        log(f"감시 중단 중 추가된 파일 {len(unseen)}개는 설정에 따라 처리하지 않습니다.")
    elif unseen:
        log(f"감시 중단 중 추가된 파일 {len(unseen)}개를 처리합니다.")

    save_state(files_state)
    return files_state


def process_cycle(files_state):
    current_files = get_xlsm_files()

    if current_files is None:
        log(f"경고: 감시 폴더에 접근할 수 없습니다. 다음 주기에 다시 확인합니다: {INVOICE_FOLDER}")
        return

    # 삭제된 파일은 처리 기록에서도 제거합니다. (다시 넣으면 신규로 처리)
    removed = [path for path in files_state if path not in current_files]
    for path in removed:
        files_state.pop(path, None)
    if removed:
        save_state(files_state)

    targets = collect_targets(current_files, files_state, time.time())

    # 파일명이 여러 개 한꺼번에 추가되면 순서대로 각각 처리합니다.
    for path, reason in targets:
        file_path = Path(path)
        previous = files_state.get(path)

        # [수정 W9] 내용이 바뀌지 않은 파일의 재시도는 복사 완료 확인을 생략합니다.
        is_retry = (
            previous is not None
            and previous.get("status") in ("failed", "waiting_scm")
            and previous.get("signature") == signature_of(current_files[path])
        )
        quiet = is_retry and previous.get("status") == "waiting_scm"

        if not quiet:
            log(f"새 인보이스 파일 감지: {file_path.name} ({reason})")

        if is_retry:
            stable = "ok"
        else:
            log("파일 복사가 완료될 때까지 기다립니다.")
            stable = wait_until_file_is_stable(file_path)

        if stable == "missing":
            log(f"파일이 사라져 처리를 건너뜁니다: {file_path.name}")
            files_state.pop(path, None)
            save_state(files_state)
            continue

        try:
            stat = file_path.stat()
            signature = [stat.st_size, stat.st_mtime_ns]
        except FileNotFoundError:
            files_state.pop(path, None)
            save_state(files_state)
            continue

        if stable == "timeout":
            log(
                f"파일이 {STABLE_WAIT_TIMEOUT_SECONDS}초 동안 안정되지 않았습니다: "
                f"{file_path.name}"
            )
            record_result(files_state, path, signature, False, previous)
            save_state(files_state)
            continue

        if not quiet:
            log(f"파일 준비 완료: {file_path.name}")

        outcome = run_invoice_automation(file_path, quiet=quiet)

        if outcome == "scm_locked":
            record_waiting(files_state, path, signature, previous)
        else:
            # 대기 상태에서 넘어온 경우 실패 횟수는 대기 전 값부터 셉니다.
            record_result(files_state, path, signature, outcome == "success", previous)
        save_state(files_state)


def main():
    # [수정 W4] 감시 프로그램이 두 개 실행되면 같은 파일을 동시에 처리하여
    #          SCM 중복 입력이 생길 수 있으므로 하나만 실행되게 합니다.
    instance_lock = FileLock(WATCHER_LOCK_FILE)
    if not instance_lock.try_acquire():
        log("이미 다른 감시 프로그램이 실행 중입니다. 이 창은 종료합니다.")
        return

    try:
        _main()
    finally:
        instance_lock.release()


def _main():
    log("=" * 60)
    log("인보이스 폴더 감시 프로그램 시작")
    log(f"감시 폴더: {INVOICE_FOLDER}")
    log(f"자동화 파일: {SCRIPT_FILE}")
    log(f"로그 파일: {LOG_FILE}")
    log("새 XLSM 파일이 추가되면 복사 완료 후 자동 실행합니다.")
    log("종료하려면 이 창에서 Ctrl+C를 누르세요.")
    log("=" * 60)

    if not INVOICE_FOLDER.exists():
        log(f"오류: 감시 폴더가 없습니다: {INVOICE_FOLDER}")
        return

    if not AUTOMATION_FOLDER.exists():
        log(f"오류: 자동화 폴더가 없습니다: {AUTOMATION_FOLDER}")
        return

    if not SCRIPT_FILE.exists():
        log(f"오류: 자동화 파일이 없습니다: {SCRIPT_FILE}")
        return

    # [수정 W7] 시작 시 SCM 파일 상태를 미리 알려 줍니다. (로그상 반복된 '여러 개' 오류 대비)
    try:
        scm_files = [
            file for file in SCM_FOLDER.glob(f"{SCM_FILE_PREFIX}*")
            if file.suffix.lower() == ".xlsm"
            and not file.name.startswith("~$") and "_테스트" not in file.stem
        ]
        if len(scm_files) != 1:
            log(
                f"경고: 작업 대상 SCM 파일이 {len(scm_files)}개입니다. "
                "정확히 1개여야 처리됩니다: "
                + ", ".join(file.name for file in scm_files)
            )
    except OSError:
        pass

    current_files = get_xlsm_files() or {}
    log(f"시작 시 폴더의 XLSM 파일: {len(current_files)}개")

    files_state = initialize_state(current_files)
    log("새로 추가되는 XLSM 파일을 기다립니다.")

    while True:
        try:
            process_cycle(files_state)
        except KeyboardInterrupt:
            raise
        except Exception as error:
            # [수정 W6] 예상하지 못한 오류가 나도 감시를 멈추지 않고 기록 후 계속합니다.
            log(f"감시 중 예외가 발생했습니다: {error}")
            for line in traceback.format_exc().splitlines():
                log(f"[오류 상세] {line}")

        time.sleep(CHECK_INTERVAL_SECONDS)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log("사용자가 감시 프로그램을 종료했습니다.")
