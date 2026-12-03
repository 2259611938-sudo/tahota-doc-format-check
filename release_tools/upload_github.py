# -*- coding: utf-8 -*-
"""把发布目录整体上传到 GitHub 仓库（免 git，走 gh api，兼容 Windows 沙盒环境）。

用法:
    python release_tools/upload_github.py            # 上传当前目录
    python release_tools/upload_github.py --dry-run  # 只列出将要上传的文件
仓库不存在时自动创建（公开）。
"""
import base64
import io
import json
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OWNER = "2259611938-sudo"
REPO = "tahota-doc-format-check"
DESC = ("泰和泰律师事务所法律文书格式与低级文字错误检查 Skill：错别字/错标点/错序号/"
        "重复字/日期非法/字体字号/行距/缩进/页边距/标题层级。只检查不修改。")

SKIP_DIRS = {".git", "__pycache__", ".work"}


def gh():
    p = shutil.which("gh")
    if not p:
        for cand in (r"C:\Program Files\GitHub CLI\gh.exe",
                     r"C:\Program Files (x86)\GitHub CLI\gh.exe"):
            if os.path.exists(cand):
                return cand
        raise SystemExit("[错误] 找不到 gh CLI")
    return p


def api(method, path, body=None):
    cmd = [gh(), "api", "--method", method, path]
    if body is not None:
        cmd += ["--input", "-"]
    r = subprocess.run(cmd, input=body, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    return r.returncode, r.stdout, r.stderr


def repo_exists():
    code, _, _ = api("GET", "repos/%s/%s" % (OWNER, REPO))
    return code == 0


def create_repo():
    body = json.dumps({"name": REPO, "description": DESC, "private": False,
                       "has_issues": True, "has_wiki": False})
    code, out, err = api("POST", "user/repos", body)
    if code != 0:
        raise SystemExit("[错误] 建仓失败:\n%s" % (err or out)[:600])
    print("[OK] 仓库已创建: github.com/%s/%s" % (OWNER, REPO))


def collect():
    files = []
    for dirpath, dirnames, filenames in os.walk(ROOT):
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS]
        for fn in sorted(filenames):
            p = os.path.join(dirpath, fn)
            rel = os.path.relpath(p, ROOT).replace("\\", "/")
            files.append((rel, p))
    return files


def get_sha(rel):
    """已存在的文件需要带上 sha 才能更新；不存在返回 None。"""
    code, out, _ = api("GET", "repos/%s/%s/contents/%s" % (OWNER, REPO, rel))
    if code != 0:
        return None
    try:
        return json.loads(out)["sha"]
    except Exception:
        return None


def upload(files, dry):
    ok = fail = 0
    for rel, p in files:
        if dry:
            print("  %s" % rel)
            continue
        data = io.open(p, "rb").read()
        sha = get_sha(rel)
        body = {"message": "release: %s" % rel,
                "content": base64.b64encode(data).decode()}
        if sha:
            body["sha"] = sha
        payload = json.dumps(body)
        code, out, err = api("PUT", "repos/%s/%s/contents/%s" % (OWNER, REPO, rel),
                             payload)
        if code == 0:
            ok += 1
            print("[OK] %s" % rel)
        else:
            fail += 1
            print("[FAIL] %s -> %s" % (rel, (err or out)[:200]))
    print("完成：成功 %d 个，失败 %d 个（共 %d 个文件）" % (ok, fail, len(files)))
    return fail == 0


def main():
    dry = "--dry-run" in sys.argv
    if not repo_exists():
        if dry:
            print("[dry-run] 仓库不存在，将创建 %s/%s" % (OWNER, REPO))
        else:
            create_repo()
    else:
        print("[OK] 仓库已存在: github.com/%s/%s" % (OWNER, REPO))
    files = collect()
    print("共 %d 个文件%s:" % (len(files), "（模拟）" if dry else ""))
    if not upload(files, dry):
        sys.exit(1)


if __name__ == "__main__":
    main()
