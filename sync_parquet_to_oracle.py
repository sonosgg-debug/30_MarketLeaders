# -*- coding: utf-8 -*-
"""
sync_parquet_to_oracle.py
로컬(D:\AI Investing\99 InvestingwithAI\data\)의 일봉(historical) 및 수급(investor_flow)
Parquet 데이터를 오라클 서버(168.110.38.90:/home/ubuntu/apps/data/)로 동기화합니다.
"""

import sys
import tarfile
import tempfile
import subprocess
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
KEY_FILE = ROOT_DIR / "00 API Key" / "ssh-key-2026-10-24.key"
SRC_DATA_DIR = ROOT_DIR / "99 InvestingwithAI" / "data"
HOST_IP = "168.110.38.90"
USER = "ubuntu"
REMOTE_DATA_DIR = "/home/ubuntu/apps/data"
SUBDIRS = ["historical", "investor_flow"]


def run_ssh(cmd_str: str):
    return subprocess.run(
        [
            "ssh", "-i", str(KEY_FILE),
            "-o", "StrictHostKeyChecking=no",
            "-o", "ConnectTimeout=15",
            f"{USER}@{HOST_IP}",
            cmd_str,
        ],
        text=True, capture_output=True, encoding="utf-8", errors="replace",
    )


def run_scp(local_file: Path, remote_dest: str):
    return subprocess.run(
        [
            "scp", "-i", str(KEY_FILE),
            "-o", "StrictHostKeyChecking=no",
            "-o", "ConnectTimeout=15",
            str(local_file),
            f"{USER}@{HOST_IP}:{remote_dest}",
        ],
        text=True, capture_output=True, encoding="utf-8", errors="replace",
    )


def main():
    print("=" * 60)
    print("  Parquet (historical + investor_flow) -> Oracle Server Sync")
    print(f"  Source: {SRC_DATA_DIR}")
    print(f"  Target: {USER}@{HOST_IP}:{REMOTE_DATA_DIR}")
    print("=" * 60)

    if not KEY_FILE.exists():
        print(f"[ERROR] SSH Key not found: {KEY_FILE}")
        sys.exit(1)

    for sub in SUBDIRS:
        if not (SRC_DATA_DIR / sub).is_dir():
            print(f"[ERROR] Source dir not found: {SRC_DATA_DIR / sub}")
            sys.exit(1)

    with tempfile.NamedTemporaryFile(suffix=".tar", delete=False) as tmp:
        tmp_tar = Path(tmp.name)

    try:
        # Parquet은 이미 내부 압축(snappy/zstd)되어 있어 비압축 tar로 묶으면 CPU 절약 & 초고속
        print("\n[1/3] Parquet 파일 패키징 중...")
        file_cnt = 0
        with tarfile.open(tmp_tar, "w") as tar:
            for sub in SUBDIRS:
                sub_path = SRC_DATA_DIR / sub
                for f in sorted(sub_path.glob("*.parquet")):
                    tar.add(f, arcname=f"{sub}/{f.name}")
                    file_cnt += 1
        sz_mb = tmp_tar.stat().st_size / (1024 * 1024)
        print(f"      총 {file_cnt:,}개 파일 패키징 완료 ({sz_mb:.1f} MB)")

        print("\n[2/3] 오라클 서버로 전송 중...")
        remote_tar = "/home/ubuntu/tmp_parquet_sync.tar"
        res_scp = run_scp(tmp_tar, remote_tar)
        if res_scp.returncode != 0:
            print(f"[FAIL] SCP 전송 실패: {res_scp.stderr}")
            sys.exit(1)
        print("      SCP 전송 완료.")

        print("\n[3/3] 오라클 서버 압축 해제 및 검증 중...")
        cmd = (
            f"mkdir -p {REMOTE_DATA_DIR} && "
            f"tar -xf {remote_tar} -C {REMOTE_DATA_DIR}/ && "
            f"rm -f {remote_tar} && "
            f"echo \"historical: $(ls {REMOTE_DATA_DIR}/historical/*.parquet 2>/dev/null | wc -l) files\" && "
            f"echo \"investor_flow: $(ls {REMOTE_DATA_DIR}/investor_flow/*.parquet 2>/dev/null | wc -l) files\""
        )
        res_ssh = run_ssh(cmd)
        if res_ssh.returncode != 0:
            print(f"[FAIL] 원격 해제 실패: {res_ssh.stderr}")
            sys.exit(1)
        print(res_ssh.stdout.strip())
        print("\n[SUCCESS] 오라클 서버 Parquet 동기화 완료!")
    finally:
        if tmp_tar.exists():
            tmp_tar.unlink()


if __name__ == "__main__":
    main()
