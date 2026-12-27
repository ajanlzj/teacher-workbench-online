# -*- coding: utf-8 -*-
r"""教师工作台 · AI 教研任务读写工具

用法：
  python tw_task.py show --id <任务记录ID>
      读取「教研生成任务库」中该任务的类型、标题、学科、年级、材料内容、附加要求等，输出 JSON。
  python tw_task.py done --id <任务记录ID> --file "D:\教师工作台\成品\xxx.docx" [--category AI生成]
      把成品文件作为附件上传，登记到在线「文件资料」（默认分类「AI生成」），
      并把该任务状态改为「已生成」、写入生成结果。
  python tw_task.py pending
      列出当前「待处理 / 生成中」的任务。
  python tw_task.py backup [--dir "D:\教师工作台\文件资料"] [--all]
      把在线「文件资料」的附件下载到本机目录留底（默认 D:\教师工作台\文件资料）。
      同名文件已存在则跳过；加 --all 则重新下载全部（覆盖）。

环境：需要在装有 WorkBuddy 且已登录的本机运行（脚本复用本机 library 技能里的数据库/附件工具）。
"""
import argparse
import datetime
import glob
import json
import os
import re
import subprocess
import sys
import urllib.request

_CFG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tw_task.config.json")


def _load_cfg():
    p = os.environ.get("TW_TASK_CONFIG") or _CFG_PATH
    if os.path.isfile(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


_CFG = _load_cfg()
# 这两个表 ID 每个人自己工作台不一样，必须填自己的（见 README「第七节」）
DB_GENTASK = os.environ.get("TW_DB_GENTASK") or str(_CFG.get("gentask_db") or "")
DB_FILEDOC = os.environ.get("TW_DB_FILEDOC") or str(_CFG.get("filedoc_db") or "")


def _require_db(name, value):
    if not value:
        sys.exit(
            "缺少配置：%s 的表 ID 未填写。\n"
            "请在 tw_task.py 同目录新建 tw_task.config.json（或设环境变量），内容示例：\n"
            '  {"gentask_db": "你的教研生成任务库表ID", "filedoc_db": "你的文件资料表ID"}\n'
            "表 ID 可在自己的 WorkBuddy 空间「数据表」里打开对应表后，从链接或表信息里复制。" % name
        )

MIME = {
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".doc": "application/msword",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".ppt": "application/vnd.ms-powerpoint",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".xls": "application/vnd.ms-excel",
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".svg": "image/svg+xml",
    ".html": "text/html",
    ".htm": "text/html",
    ".md": "text/markdown",
    ".txt": "text/plain",
    ".csv": "text/csv",
    ".zip": "application/zip",
}


def _find_scripts():
    roots = [
        r"C:\Users\Administrator\.workbuddy\plugins\cache\workbuddy-builtin\skill-library",
        os.path.expanduser(r"~\.workbuddy\plugins\cache\workbuddy-builtin\skill-library"),
    ]
    hits = []
    for root in roots:
        hits += glob.glob(os.path.join(root, "*", "database", "db_query.py"))
    if not hits:
        sys.exit("找不到 library 数据库脚本（db_query.py），请确认 WorkBuddy 已安装且本机用户为 Administrator。")
    hits.sort()
    return os.path.dirname(hits[-1])


def _run(cmd, stdin=None):
    p = subprocess.run(cmd, input=stdin, capture_output=True, text=True, encoding="utf-8", errors="replace")
    return p.returncode, p.stdout or "", p.stderr or ""


def _parse(out, tag):
    for line in out.splitlines():
        if line.startswith(tag):
            raw = line[len(tag):].strip()
            try:
                return json.loads(raw)
            except Exception:
                return {"raw": raw}
    return None


def _query_record(dbq, database_id, record_id):
    rc, out, err = _run([sys.executable, dbq, "--target", database_id, "--target-kind", "id",
                         "--ask", "record", "--record-id", record_id])
    data = _parse(out, "KS_DB_QUERY_OK")
    if not data:
        sys.exit("读取任务失败：%s %s" % (out.strip()[:400], err.strip()[:400]))
    return data.get("fields", {})


def cmd_show(args):
    _require_db("教研生成任务库 gentask_db", DB_GENTASK)
    dbq = os.path.join(_find_scripts(), "db_query.py")
    fields = _query_record(dbq, DB_GENTASK, args.id)
    print(json.dumps({"record_id": args.id, "fields": fields}, ensure_ascii=False, indent=2))


def cmd_pending(args):
    _require_db("教研生成任务库 gentask_db", DB_GENTASK)
    dbq = os.path.join(_find_scripts(), "db_query.py")
    rc, out, err = _run([sys.executable, dbq, "--target", DB_GENTASK, "--target-kind", "id",
                         "--ask", "records", "--limit", "200"])
    data = _parse(out, "KS_DB_QUERY_OK")
    if not data:
        sys.exit("读取任务列表失败：%s %s" % (out.strip()[:400], err.strip()[:400]))
    rows = [r for r in data.get("results", []) if str(r.get("状态", "")) in ("待处理", "生成中")]
    slim = [{"record_id": r.get("record_id"), "任务编号": r.get("任务编号"), "类型": r.get("类型"),
             "标题": r.get("标题"), "学科": r.get("学科"), "状态": r.get("状态")} for r in rows]
    print(json.dumps({"count": len(slim), "pending": slim}, ensure_ascii=False, indent=2))


def cmd_done(args):
    _require_db("教研生成任务库 gentask_db", DB_GENTASK)
    _require_db("文件资料 filedoc_db", DB_FILEDOC)
    path = os.path.abspath(args.file)
    if not os.path.isfile(path):
        sys.exit("文件不存在：%s" % path)
    scripts = _find_scripts()
    attachment_py = os.path.join(os.path.dirname(scripts), "attachment", "attachment.py")
    db_edit = os.path.join(scripts, "db_edit.py")
    name = args.name or os.path.basename(path)
    size = os.path.getsize(path)
    ext = os.path.splitext(name)[1].lower()
    mime = MIME.get(ext, "application/octet-stream")
    media = "image" if mime.startswith("image/") else "file"

    # 1) 上传附件
    rc, out, err = _run([sys.executable, attachment_py, "upload", "--node-id", DB_FILEDOC,
                         "--path", path, "--file-name", name])
    att = _parse(out, "KS_ATTACHMENT_UPLOAD_OK")
    if not att or not att.get("attachment_id"):
        sys.exit("附件上传失败：%s %s" % (out.strip()[:400], err.strip()[:400]))
    att_id = att["attachment_id"]

    # 2) 登记到「文件资料」
    today = datetime.datetime.now().strftime("%m-%d")
    filedoc_payload = {"records": [{"properties": {
        "文件名": {"text": name},
        "日期": {"text": today},
        "分类": {"text": args.category or "AI生成"},
        "附件": {"attachment": [{"name": name, "attachmentId": att_id, "fileType": mime,
                                 "fileSize": size, "mediaType": media}]},
    }}]}
    rc, out, err = _run([sys.executable, db_edit, "--database-id", DB_FILEDOC,
                         "--op", "set-records", "--stdin"], stdin=json.dumps(filedoc_payload, ensure_ascii=False))
    ok1 = _parse(out, "KS_DB_EDIT_OK")
    if not ok1:
        sys.exit("登记文件资料失败：%s %s" % (out.strip()[:400], err.strip()[:400]))

    # 3) 回写任务状态
    result_text = "已生成成品：《%s》；AI 生成，保存于 %s；已备份到「文件资料 → %s」" % (
        name, path, args.category or "AI生成")
    task_payload = {"records": [{"record_id": args.id, "properties": {
        "状态": {"text": "已生成"},
        "生成结果": {"text": result_text},
    }}]}
    rc, out, err = _run([sys.executable, db_edit, "--database-id", DB_GENTASK,
                         "--op", "set-records", "--stdin"], stdin=json.dumps(task_payload, ensure_ascii=False))
    ok2 = _parse(out, "KS_DB_EDIT_OK")
    if not ok2:
        sys.exit("回写任务状态失败：%s %s" % (out.strip()[:400], err.strip()[:400]))

    print(json.dumps({"ok": True, "record_id": args.id, "file": path, "file_name": name,
                      "attachment_id": att_id, "category": args.category or "AI生成",
                      "filedoc_result": ok1.get("add_count", ok1), "task_result": result_text},
                     ensure_ascii=False, indent=2))


def _safe_name(name):
    """去掉 Windows 文件名不允许的字符，保留中文。"""
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", str(name or "").strip())
    s = s.strip(" .")
    return s or "未命名文件"


def _att_items(v):
    """附件字段在不同接口下可能是 list / dict，统一取 AttachmentItem 列表。"""
    if isinstance(v, list):
        return [x for x in v if isinstance(x, dict)]
    if isinstance(v, dict):
        inner = v.get("attachment")
        if isinstance(inner, list):
            return [x for x in inner if isinstance(x, dict)]
        if v.get("attachmentId") or v.get("attachment_id"):
            return [v]
    return []


def cmd_backup(args):
    """把在线「文件资料」里的附件下载到本机目录留底备份。"""
    _require_db("文件资料 filedoc_db", DB_FILEDOC)
    dbq = os.path.join(_find_scripts(), "db_query.py")
    attachment_py = os.path.join(os.path.dirname(_find_scripts()), "attachment", "attachment.py")
    rc, out, err = _run([sys.executable, dbq, "--target", DB_FILEDOC, "--target-kind", "id",
                         "--ask", "records", "--limit", "500"])
    data = _parse(out, "KS_DB_QUERY_OK")
    if not data:
        sys.exit("读取文件资料失败：%s %s" % (out.strip()[:400], err.strip()[:400]))
    rows = data.get("results") or []
    dest = os.path.abspath(args.dir or r"D:\教师工作台\文件资料")
    os.makedirs(dest, exist_ok=True)

    downloaded, existed, moved, failed, no_att = [], [], [], [], []
    need = max(1, args.limit or 0) if args.limit else 0
    for r in rows:
        name = str(r.get("文件名") or "").strip()
        items = _att_items(r.get("附件"))
        if not items:
            no_att.append(name or str(r.get("record_id") or ""))
            continue
        att = items[0]
        att_id = str(att.get("attachmentId") or att.get("attachment_id") or "").strip()
        if not att_id:
            failed.append({"name": name, "reason": "缺少 attachmentId"})
            continue
        safe = _safe_name(name or att.get("name") or att_id)
        # 按「文件夹」分子目录（没有文件夹则用分类，再没有归到「未分类」）
        folder_raw = str(r.get("文件夹") or "").strip() or str(r.get("分类") or "").strip() or "未分类"
        folder = _safe_name(folder_raw)
        sub = os.path.join(dest, folder)
        target = os.path.join(sub, safe)
        legacy = os.path.join(dest, safe)   # 旧版平铺在根目录的留底文件
        rel = folder + "/" + safe
        if (not args.all) and os.path.isfile(target) and os.path.getsize(target) > 0:
            existed.append(rel)
            continue
        if (not args.all) and (not os.path.isfile(target)) and os.path.isfile(legacy) and os.path.getsize(legacy) > 0:
            os.makedirs(sub, exist_ok=True)
            os.replace(legacy, target)
            moved.append(rel)
            continue
        if need and len(downloaded) >= need:
            break
        rc, out, err = _run([sys.executable, attachment_py, "download",
                             "--node-id", DB_FILEDOC, "--attachment-id", att_id])
        d = _parse(out, "KS_ATTACHMENT_DOWNLOAD")
        url = (d or {}).get("download_url") or ""
        if not url:
            failed.append({"name": name, "reason": (out.strip() or err.strip())[:120] or "无下载链接"})
            continue
        try:
            os.makedirs(sub, exist_ok=True)
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=60) as resp:
                blob = resp.read()
            tmp = target + ".part"
            with open(tmp, "wb") as f:
                f.write(blob)
            os.replace(tmp, target)
            downloaded.append({"name": rel, "size": len(blob)})
        except Exception as e:  # noqa: BLE001
            failed.append({"name": name, "reason": str(e)[:160]})

    print(json.dumps({
        "ok": not failed,
        "dest": dest,
        "layout": "按「文件夹」分目录：<目录>/<文件夹>/<文件名>（无文件夹/分类的归到 未分类）",
        "total": len(rows),
        "downloaded_count": len(downloaded),
        "moved_count": len(moved),
        "existed_count": len(existed),
        "failed_count": len(failed),
        "no_attachment_count": len(no_att),
        "downloaded": downloaded,
        "moved": moved,
        "failed": failed,
    }, ensure_ascii=False, indent=2))


def main():
    ap = argparse.ArgumentParser(description="教师工作台 AI 教研任务读写工具")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("show", help="读取任务详情")
    p.add_argument("--id", required=True)
    p.set_defaults(func=cmd_show)
    p = sub.add_parser("done", help="登记成品并回写状态")
    p.add_argument("--id", required=True)
    p.add_argument("--file", required=True)
    p.add_argument("--name", default="")
    p.add_argument("--category", default="AI生成")
    p.set_defaults(func=cmd_done)
    p = sub.add_parser("pending", help="列出待处理任务")
    p.set_defaults(func=cmd_pending)
    p = sub.add_parser("backup", help="把在线文件资料附件下载到本机留底")
    p.add_argument("--dir", default="")
    p.add_argument("--all", action="store_true", help="全部重新下载（覆盖同名文件）")
    p.add_argument("--limit", type=int, default=0, help="本次最多下载几个（默认不限）")
    p.set_defaults(func=cmd_backup)
    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
