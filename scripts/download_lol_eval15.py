"""
Download the official LOL-v1 eval15 benchmark split (15 low/normal-light real-world image pairs)
using HTTP Range requests against the publicly accessible HF-Mirror of the LOL dataset:
https://hf-mirror.com/datasets/geekyrakshit/LoL-Dataset

Original Dataset Citation:
Wei C, Wang W, Yang W, Liu J. Deep Retinex Decomposition for Low-Light Enhancement[C]//BMVC, 2018.
Official Project Page: https://daooshee.github.io/BMVC2018website/
"""

import io
import os
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

URL = "https://hf-mirror.com/datasets/geekyrakshit/LoL-Dataset/resolve/main/lol_dataset.zip"


def curl_head_size(url: str) -> int:
    out = subprocess.check_output(["curl.exe", "-sI", "-L", url]).decode("utf-8", "ignore")
    sizes = []
    for line in out.splitlines():
        if line.lower().startswith("content-length:"):
            sizes.append(int(line.split(":", 1)[1].strip()))
    if not sizes:
        raise RuntimeError("Could not determine remote file size.")
    return sizes[-1]


def curl_range(url: str, start: int, end: int) -> bytes:
    return subprocess.check_output(
        ["curl.exe", "-s", "-L", "-r", f"{start}-{end}", url]
    )


class RemoteRangeFile(io.RawIOBase):
    """Minimal seekable read-only file backed by HTTP Range requests via curl.exe."""

    def __init__(self, url: str, size: int):
        self.url = url
        self.size = size
        self.pos = 0
        self._tail_cache_start = max(0, size - 256 * 1024)
        self._tail_cache = curl_range(url, self._tail_cache_start, size - 1)

    def readable(self):
        return True

    def seekable(self):
        return True

    def seek(self, offset, whence=io.SEEK_SET):
        if whence == io.SEEK_SET:
            self.pos = offset
        elif whence == io.SEEK_CUR:
            self.pos += offset
        elif whence == io.SEEK_END:
            self.pos = self.size + offset
        self.pos = max(0, min(self.pos, self.size))
        return self.pos

    def tell(self):
        return self.pos

    def read(self, n=-1):
        if self.pos >= self.size:
            return b""
        if n < 0:
            n = self.size - self.pos
        end = min(self.size - 1, self.pos + n - 1)
        if self.pos >= self._tail_cache_start:
            rel_start = self.pos - self._tail_cache_start
            rel_end = end - self._tail_cache_start + 1
            data = self._tail_cache[rel_start:rel_end]
        else:
            data = curl_range(self.url, self.pos, end)
        self.pos += len(data)
        return data

    def readinto(self, b):
        data = self.read(len(b))
        b[: len(data)] = data
        return len(data)


def download_eval15(output_dir: Path):
    low_dir = output_dir / "low"
    high_dir = output_dir / "high"
    low_dir.mkdir(parents=True, exist_ok=True)
    high_dir.mkdir(parents=True, exist_ok=True)

    print(f"Querying remote LOL dataset archive: {URL}")
    total_size = curl_head_size(URL)
    print(f"Remote archive size: {total_size / (1024 * 1024):.2f} MB (using HTTP Range to fetch eval15 only)")

    rf = RemoteRangeFile(URL, total_size)
    with zipfile.ZipFile(rf, "r") as zf:
        members = [
            m for m in zf.namelist()
            if "eval15/" in m and m.lower().endswith(".png") and "__MACOSX" not in m
        ]
        print(f"Found {len(members)} PNG files in eval15 split.")
        for i, m in enumerate(sorted(members), 1):
            parts = m.replace("\\", "/").split("/")
            sub = "low" if "low" in parts else ("high" if "high" in parts else None)
            if sub is None:
                continue
            fname = parts[-1]
            dst = (low_dir if sub == "low" else high_dir) / fname
            if dst.exists() and dst.stat().st_size > 0:
                print(f"  [{i:02d}/{len(members)}] Skip existing {sub}/{fname}")
                continue
            data = zf.read(m)
            dst.write_bytes(data)
            print(f"  [{i:02d}/{len(members)}] Saved {sub}/{fname} ({len(data)/1024:.1f} KB)")

    low_cnt = len(list(low_dir.glob("*.png")))
    high_cnt = len(list(high_dir.glob("*.png")))
    print(f"Done! Downloaded {low_cnt} low-light and {high_cnt} normal-light images to {output_dir}")


if __name__ == "__main__":
    default_out = Path(__file__).resolve().parent.parent / "data" / "LOL_eval15"
    out_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else default_out
    download_eval15(out_dir)
