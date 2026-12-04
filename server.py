"""
本地论文工作台后端服务（纯 Python 标准库 + python-docx + pypdf）
"""

from __future__ import annotations

import argparse
import base64
import json
import mimetypes
import re
import shutil
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List, Optional

from docx import Document
from pypdf import PdfReader

from formatter import (
    DEFAULT_TEMPLATES,
    check_manuscript_compliance,
    extract_template_from_docx,
    format_docx_inplace,
    format_markdown_to_docx,
)

APP_DIR = Path(__file__).resolve().parent
CONFIG_FILE = APP_DIR / "config.json"
STATIC_DIR = APP_DIR / "static"
DEFAULT_WORKSPACE = APP_DIR / "workspace_data"
DEFAULT_TEMPLATE_ID = "gx_liberal_arts_undergrad"

DEFAULT_CONFIG: Dict[str, Any] = {
    "workspace_dir": str(DEFAULT_WORKSPACE),
    "host": "127.0.0.1",
    "port": 8765,
    "ai": {
        "base_url": "https://api.openai.com/v1",
        "api_key": "",
        "model": "gpt-4o-mini",
        "system_prompt": (
            "你是一位严谨的高校文科论文写作助手。请严格依据用户提供的【任务书】与【参考文献资料】，"
            "按以下 Markdown 结构输出完整论文初稿：\n"
            "# 论文中文题目\n"
            "## 摘要\n（200-300字中文摘要）\n关键词：词1 词2 词3\n"
            "## English Title\nEnglish Paper Title\n"
            "## Abstract\nEnglish abstract...\nKeywords: kw1; kw2; kw3\n"
            "## 一、引言\n### （一）研究背景与意义\n#### 1.研究背景\n正文内容[1]...\n"
            "## 参考文献\n[1] 作者. 题名[J]. 期刊, 年份(期): 页码.\n"
            "## 致谢\n致谢正文..."
        ),
    },
}


def load_config() -> Dict[str, Any]:
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    if CONFIG_FILE.exists():
        try:
            saved = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            if isinstance(saved, dict):
                cfg.update({k: v for k, v in saved.items() if k != "ai"})
                if isinstance(saved.get("ai"), dict):
                    cfg["ai"].update(saved["ai"])
        except Exception:
            pass
    ws = Path(cfg["workspace_dir"]).expanduser()
    ws.mkdir(parents=True, exist_ok=True)
    ensure_templates_dir(ws)
    return cfg


def save_config(cfg: Dict[str, Any]) -> None:
    ws = Path(cfg["workspace_dir"]).expanduser()
    ws.mkdir(parents=True, exist_ok=True)
    ensure_templates_dir(ws)
    CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def sanitize_name(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", name.strip())
    cleaned = cleaned.strip(". ")
    if not cleaned or cleaned in {".", "..", "_templates"}:
        raise ValueError("名称不能为空或包含非法字符")
    return cleaned


def ensure_templates_dir(workspace: Path) -> Path:
    tdir = workspace / "_templates"
    tdir.mkdir(parents=True, exist_ok=True)
    for tpl in DEFAULT_TEMPLATES:
        fpath = tdir / f"{tpl['id']}.json"
        if not fpath.exists():
            fpath.write_text(json.dumps(tpl, ensure_ascii=False, indent=2), encoding="utf-8")
    return tdir


def list_templates(workspace: Path) -> List[Dict[str, Any]]:
    tdir = ensure_templates_dir(workspace)
    items = []
    for p in sorted(tdir.glob("*.json")):
        try:
            items.append(json.loads(p.read_text(encoding="utf-8")))
        except Exception:
            continue
    # Put 1:1 school template first
    items.sort(key=lambda x: (0 if x.get("id") == DEFAULT_TEMPLATE_ID else 1, x.get("name", "")))
    return items


def get_template_by_id(workspace: Path, tpl_id: str) -> Optional[Dict[str, Any]]:
    for t in list_templates(workspace):
        if t.get("id") == tpl_id:
            return t
    return None


def get_paper_dir(workspace: Path, major: str, paper: str) -> Path:
    m = sanitize_name(major)
    p = sanitize_name(paper)
    target = (workspace / m / p).resolve()
    ws_resolved = workspace.resolve()
    if ws_resolved not in target.parents:
        raise ValueError("非法路径访问")
    return target


def read_paper_meta(paper_dir: Path, major_name: str = "") -> Dict[str, Any]:
    meta_file = paper_dir / "meta.json"
    default_meta: Dict[str, Any] = {
        "status": "收集文献",
        "template_id": DEFAULT_TEMPLATE_ID,
        "note": "",
        "cover": {
            "college": "继续教育学院",
            "major": major_name or paper_dir.parent.name,
            "grade": "",
            "student_id": "",
            "student_name": "",
            "direction": "",
            "advisor": "",
            "advisor_title": "",
        },
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }
    if meta_file.exists():
        try:
            data = json.loads(meta_file.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                cover_saved = data.pop("cover", None)
                default_meta.update(data)
                if isinstance(cover_saved, dict):
                    default_meta["cover"].update(cover_saved)
        except Exception:
            pass
    return default_meta


def write_paper_meta(paper_dir: Path, meta: Dict[str, Any]) -> Dict[str, Any]:
    meta["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    (paper_dir / "meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    return meta


def scan_workspace(workspace: Path) -> Dict[str, Any]:
    workspace.mkdir(parents=True, exist_ok=True)
    ensure_templates_dir(workspace)
    majors: List[Dict[str, Any]] = []
    total_papers = 0

    for major_dir in sorted(workspace.iterdir()):
        if not major_dir.is_dir() or major_dir.name.startswith(("_", ".")):
            continue
        papers = []
        for paper_dir in sorted(major_dir.iterdir()):
            if not paper_dir.is_dir() or paper_dir.name.startswith("."):
                continue
            meta = read_paper_meta(paper_dir, major_dir.name)
            mat_dir = paper_dir / "materials"
            out_dir = paper_dir / "output"
            mat_count = len([f for f in mat_dir.iterdir() if f.is_file()]) if mat_dir.exists() else 0
            out_count = len([f for f in out_dir.iterdir() if f.is_file()]) if out_dir.exists() else 0
            draft_file = paper_dir / "draft.md"
            word_count = len(re.sub(r"\s+", "", draft_file.read_text(encoding="utf-8"))) if draft_file.exists() else 0
            papers.append({
                "name": paper_dir.name,
                "major": major_dir.name,
                "status": meta.get("status", "收集文献"),
                "template_id": meta.get("template_id", DEFAULT_TEMPLATE_ID),
                "updated_at": meta.get("updated_at", ""),
                "material_count": mat_count,
                "output_count": out_count,
                "word_count": word_count,
            })
            total_papers += 1
        majors.append({
            "name": major_dir.name,
            "paper_count": len(papers),
            "papers": papers,
        })

    return {
        "workspace_dir": str(workspace.resolve()),
        "total_majors": len(majors),
        "total_papers": total_papers,
        "majors": majors,
    }


def extract_file_text(file_path: Path, max_chars: int = 30000) -> str:
    ext = file_path.suffix.lower()
    if ext in {".txt", ".md", ".csv", ".json", ".log"}:
        return file_path.read_text(encoding="utf-8", errors="ignore")[:max_chars]
    if ext == ".pdf":
        reader = PdfReader(str(file_path))
        chunks = []
        total = 0
        for idx, page in enumerate(reader.pages):
            txt = page.extract_text() or ""
            part = f"--- 第 {idx + 1} 页 ---\n{txt.strip()}\n"
            chunks.append(part)
            total += len(part)
            if total >= max_chars:
                break
        return "\n".join(chunks)[:max_chars]
    if ext == ".docx":
        doc = Document(str(file_path))
        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for tbl in doc.tables:
            for row in tbl.rows:
                parts.append(" | ".join(c.text.strip() for c in row.cells))
        return "\n".join(parts)[:max_chars]
    return f"[不支持直接提取纯文本的文件类型: {ext}]"


def call_custom_ai(ai_cfg: Dict[str, Any], prompt: str) -> str:
    base_url = str(ai_cfg.get("base_url", "")).strip().rstrip("/")
    api_key = str(ai_cfg.get("api_key", "")).strip()
    model = str(ai_cfg.get("model", "")).strip()
    system_prompt = str(ai_cfg.get("system_prompt", "")).strip()

    if not base_url or not model:
        raise ValueError("请先在「入口设置」中填写自定义 AI 接口的 Base URL 和模型名称")

    endpoint = base_url if base_url.endswith("/chat/completions") else f"{base_url}/chat/completions"
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": prompt},
        ],
        "temperature": 0.4,
    }
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"

    req = urllib.request.Request(
        endpoint,
        data=json.dumps(payload).encode("utf-8"),
        headers=headers,
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=120) as resp:
            body = json.loads(resp.read().decode("utf-8"))
            return body["choices"][0]["message"]["content"]
    except urllib.error.HTTPError as e:
        err_body = e.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"AI 接口返回错误 ({e.code}): {err_body[:300]}")
    except Exception as e:
        raise RuntimeError(f"调用自定义 AI 接口失败: {e}")


class WorkbenchHandler(BaseHTTPRequestHandler):
    server_version = "ThesisWorkbench/1.1"

    def log_message(self, format: str, *args: Any) -> None:
        return

    def _send_json(self, data: Any, status: int = HTTPStatus.OK):
        raw = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def _send_bytes(self, content: bytes, content_type: str, download_name: Optional[str] = None):
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        if download_name:
            encoded = urllib.parse.quote(download_name)
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{encoded}")
        self.end_headers()
        self.wfile.write(content)

    def _read_json(self) -> Dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0:
            return {}
        return json.loads(self.rfile.read(length).decode("utf-8"))

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)
        cfg = load_config()
        ws = Path(cfg["workspace_dir"]).expanduser()

        try:
            if path == "/" or path == "/index.html":
                self._send_bytes((STATIC_DIR / "index.html").read_bytes(), "text/html; charset=utf-8")
                return

            if path == "/api/config":
                self._send_json(cfg)
                return

            if path == "/api/workspace":
                self._send_json(scan_workspace(ws))
                return

            if path == "/api/paper":
                major = qs.get("major", [""])[0]
                paper = qs.get("paper", [""])[0]
                pdir = get_paper_dir(ws, major, paper)
                if not pdir.exists():
                    self._send_json({"error": "论文文件夹不存在"}, HTTPStatus.NOT_FOUND)
                    return
                mat_dir = pdir / "materials"
                out_dir = pdir / "output"
                mat_dir.mkdir(exist_ok=True)
                out_dir.mkdir(exist_ok=True)
                draft_file = pdir / "draft.md"
                draft = draft_file.read_text(encoding="utf-8") if draft_file.exists() else ""
                materials = [
                    {"name": f.name, "ext": f.suffix.lower(), "size": f.stat().st_size}
                    for f in sorted(mat_dir.iterdir())
                    if f.is_file()
                ]
                outputs = [
                    {
                        "name": f.name,
                        "size": f.stat().st_size,
                        "updated_at": datetime.fromtimestamp(f.stat().st_mtime).strftime("%Y-%m-%d %H:%M"),
                    }
                    for f in sorted(out_dir.iterdir(), key=lambda x: x.stat().st_mtime, reverse=True)
                    if f.is_file()
                ]
                self._send_json({
                    "major": major,
                    "paper": paper,
                    "path": str(pdir),
                    "meta": read_paper_meta(pdir, major),
                    "draft": draft,
                    "materials": materials,
                    "outputs": outputs,
                })
                return

            if path == "/api/material/raw":
                major = qs.get("major", [""])[0]
                paper = qs.get("paper", [""])[0]
                filename = qs.get("name", [""])[0]
                pdir = get_paper_dir(ws, major, paper)
                fpath = (pdir / "materials" / Path(filename).name).resolve()
                if not fpath.exists() or (pdir / "materials").resolve() not in fpath.parents:
                    self._send_json({"error": "资料文件不存在"}, HTTPStatus.NOT_FOUND)
                    return
                ctype = mimetypes.guess_type(str(fpath))[0] or "application/octet-stream"
                self._send_bytes(fpath.read_bytes(), ctype)
                return

            if path == "/api/material/text":
                major = qs.get("major", [""])[0]
                paper = qs.get("paper", [""])[0]
                filename = qs.get("name", [""])[0]
                pdir = get_paper_dir(ws, major, paper)
                fpath = (pdir / "materials" / Path(filename).name).resolve()
                if not fpath.exists() or (pdir / "materials").resolve() not in fpath.parents:
                    self._send_json({"error": "资料文件不存在"}, HTTPStatus.NOT_FOUND)
                    return
                self._send_json({"name": fpath.name, "text": extract_file_text(fpath)})
                return

            if path == "/api/output/download":
                major = qs.get("major", [""])[0]
                paper = qs.get("paper", [""])[0]
                filename = qs.get("name", [""])[0]
                pdir = get_paper_dir(ws, major, paper)
                fpath = (pdir / "output" / Path(filename).name).resolve()
                if not fpath.exists() or (pdir / "output").resolve() not in fpath.parents:
                    self._send_json({"error": "输出文件不存在"}, HTTPStatus.NOT_FOUND)
                    return
                self._send_bytes(
                    fpath.read_bytes(),
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    download_name=fpath.name,
                )
                return

            if path == "/api/templates":
                self._send_json({"templates": list_templates(ws)})
                return

            self._send_json({"error": "Not Found"}, HTTPStatus.NOT_FOUND)
        except Exception as e:
            self._send_json({"error": str(e)}, HTTPStatus.BAD_REQUEST)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        cfg = load_config()
        ws = Path(cfg["workspace_dir"]).expanduser()

        try:
            body = self._read_json()

            if path == "/api/shutdown":
                self._send_json({"ok": True, "message": "服务即将关闭"})
                threading.Timer(0.3, self.server.shutdown).start()
                return

            if path == "/api/config":
                new_ws = str(body.get("workspace_dir", cfg["workspace_dir"])).strip()
                if new_ws:
                    cfg["workspace_dir"] = str(Path(new_ws).expanduser())
                if "port" in body:
                    cfg["port"] = int(body["port"])
                if isinstance(body.get("ai"), dict):
                    cfg["ai"].update(body["ai"])
                save_config(cfg)
                self._send_json({"ok": True, "config": cfg})
                return

            if path == "/api/major/create":
                name = sanitize_name(body.get("name", ""))
                (ws / name).mkdir(parents=True, exist_ok=True)
                self._send_json({"ok": True, "major": name})
                return

            if path == "/api/paper/create":
                major = sanitize_name(body.get("major", ""))
                paper = sanitize_name(body.get("paper", ""))
                template_id = body.get("template_id", DEFAULT_TEMPLATE_ID)
                pdir = get_paper_dir(ws, major, paper)
                (pdir / "materials").mkdir(parents=True, exist_ok=True)
                (pdir / "output").mkdir(parents=True, exist_ok=True)
                draft_file = pdir / "draft.md"
                if not draft_file.exists():
                    draft_file.write_text(
                        f"# {paper}\n\n"
                        f"## 摘要\n\n在此输入中文摘要内容（200～300字）……\n\n"
                        f"关键词：关键词一 关键词二 关键词三\n\n"
                        f"## English Title\nEnglish Title Here\n\n"
                        f"## Abstract\nEnglish abstract here...\n\n"
                        f"Keywords: Keyword 1; Keyword 2; Keyword 3\n\n"
                        f"## 一、引言\n\n### （一）研究背景与意义\n\n#### 1.研究背景\n\n在此撰写研究背景[1]……\n\n"
                        f"## 参考文献\n\n[1] 作者. 论文题目[J]. 期刊名, 2025(1): 1-10.\n\n"
                        f"## 致谢\n\n感谢指导教师与家人的支持。\n",
                        encoding="utf-8",
                    )
                meta = read_paper_meta(pdir, major)
                meta["template_id"] = template_id
                write_paper_meta(pdir, meta)
                self._send_json({"ok": True, "major": major, "paper": paper})
                return

            if path == "/api/paper/save":
                major = body.get("major", "")
                paper = body.get("paper", "")
                pdir = get_paper_dir(ws, major, paper)
                if not pdir.exists():
                    raise ValueError("论文文件夹不存在")
                if "draft" in body:
                    (pdir / "draft.md").write_text(str(body["draft"]), encoding="utf-8")
                meta = read_paper_meta(pdir, major)
                for key in ("status", "template_id", "note"):
                    if key in body:
                        meta[key] = body[key]
                if isinstance(body.get("cover"), dict):
                    meta["cover"].update(body["cover"])
                write_paper_meta(pdir, meta)
                self._send_json({"ok": True, "meta": meta})
                return

            if path == "/api/paper/delete":
                major = body.get("major", "")
                paper = body.get("paper", "")
                pdir = get_paper_dir(ws, major, paper)
                if pdir.exists():
                    shutil.rmtree(pdir)
                self._send_json({"ok": True})
                return

            if path == "/api/material/upload":
                major = body.get("major", "")
                paper = body.get("paper", "")
                filename = sanitize_name(body.get("filename", ""))
                b64 = body.get("content_base64", "")
                pdir = get_paper_dir(ws, major, paper)
                mat_dir = pdir / "materials"
                mat_dir.mkdir(parents=True, exist_ok=True)
                raw = base64.b64decode(b64)
                (mat_dir / filename).write_bytes(raw)
                self._send_json({"ok": True, "name": filename, "size": len(raw)})
                return

            if path == "/api/material/delete":
                major = body.get("major", "")
                paper = body.get("paper", "")
                filename = Path(body.get("filename", "")).name
                pdir = get_paper_dir(ws, major, paper)
                fpath = (pdir / "materials" / filename).resolve()
                if fpath.exists() and (pdir / "materials").resolve() in fpath.parents:
                    fpath.unlink()
                self._send_json({"ok": True})
                return

            if path == "/api/ai/prompt":
                major = body.get("major", "")
                paper = body.get("paper", "")
                selected_files = body.get("materials", [])
                instruction = body.get("instruction", "").strip()
                pdir = get_paper_dir(ws, major, paper)
                parts = [f"【论文题目】{paper}", f"【所属专业】{major}"]
                if instruction:
                    parts.append(f"【补充要求】{instruction}")
                for fname in selected_files:
                    fpath = pdir / "materials" / Path(fname).name
                    if fpath.exists():
                        parts.append(f"\n=== 参考资料：{fpath.name} ===\n{extract_file_text(fpath, 10000)}")
                parts.append(
                    "\n请结合以上任务书和参考文献，按学校文科论文规范撰写完整初稿（使用 Markdown：# 标题、## 摘要、关键词：、## English Title、## Abstract、Keywords:、## 一、引言、### （一）...、#### 1....、## 参考文献 [1]...、## 致谢）。"
                )
                self._send_json({"prompt": "\n".join(parts)})
                return

            if path == "/api/ai/generate":
                prompt = str(body.get("prompt", "")).strip()
                if not prompt:
                    raise ValueError("提示词不能为空")
                result = call_custom_ai(cfg["ai"], prompt)
                self._send_json({"ok": True, "content": result})
                return

            if path == "/api/format/check":
                draft = str(body.get("draft", ""))
                tpl_id = str(body.get("template_id", DEFAULT_TEMPLATE_ID))
                tpl = get_template_by_id(ws, tpl_id) or DEFAULT_TEMPLATES[0]
                self._send_json(check_manuscript_compliance(draft, tpl))
                return

            if path == "/api/format/docx_inplace":
                major = body.get("major", "")
                paper = body.get("paper", "")
                filename = sanitize_name(body.get("filename", "稿件.docx"))
                b64 = body.get("content_base64", "")
                tpl_id = str(body.get("template_id", DEFAULT_TEMPLATE_ID))
                pdir = get_paper_dir(ws, major, paper)
                tpl = get_template_by_id(ws, tpl_id) or DEFAULT_TEMPLATES[0]
                tmp_in = pdir / "output" / f"_src_{int(time.time())}.docx"
                tmp_in.write_bytes(base64.b64decode(b64))
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                stem = Path(filename).stem
                out_name = f"{sanitize_name(stem)}_1比1原位洗版_{stamp}.docx"
                out_path = pdir / "output" / out_name
                try:
                    format_docx_inplace(tmp_in, out_path, tpl)
                finally:
                    if tmp_in.exists():
                        tmp_in.unlink()
                self._send_json({
                    "ok": True,
                    "filename": out_name,
                    "path": str(out_path),
                    "download_url": (
                        f"/api/output/download?major={urllib.parse.quote(major)}"
                        f"&paper={urllib.parse.quote(paper)}&name={urllib.parse.quote(out_name)}"
                    ),
                })
                return

            if path == "/api/format/export":
                major = body.get("major", "")
                paper = body.get("paper", "")
                draft = str(body.get("draft", ""))
                tpl_id = str(body.get("template_id", DEFAULT_TEMPLATE_ID))
                pdir = get_paper_dir(ws, major, paper)
                tpl = get_template_by_id(ws, tpl_id)
                if not tpl:
                    raise ValueError(f"未找到模板：{tpl_id}")
                (pdir / "draft.md").write_text(draft, encoding="utf-8")
                meta = read_paper_meta(pdir, major)
                if isinstance(body.get("cover"), dict):
                    meta["cover"].update(body["cover"])
                meta["template_id"] = tpl_id
                write_paper_meta(pdir, meta)

                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                out_name = f"{sanitize_name(paper)}_排版成稿_{stamp}.docx"
                out_path = pdir / "output" / out_name
                format_markdown_to_docx(draft, tpl, out_path, paper_title_fallback=paper, cover_meta=meta.get("cover"))
                self._send_json({
                    "ok": True,
                    "filename": out_name,
                    "path": str(out_path),
                    "download_url": (
                        f"/api/output/download?major={urllib.parse.quote(major)}"
                        f"&paper={urllib.parse.quote(paper)}&name={urllib.parse.quote(out_name)}"
                    ),
                })
                return

            if path == "/api/templates/save":
                tpl = body.get("template")
                if not isinstance(tpl, dict) or not tpl.get("id") or not tpl.get("name"):
                    raise ValueError("模板缺少必要字段 id 或 name")
                tpl_id = sanitize_name(str(tpl["id"]))
                tpl["id"] = tpl_id
                tdir = ensure_templates_dir(ws)
                (tdir / f"{tpl_id}.json").write_text(json.dumps(tpl, ensure_ascii=False, indent=2), encoding="utf-8")
                self._send_json({"ok": True, "template": tpl})
                return

            if path == "/api/templates/import_docx":
                name = str(body.get("name", "")).strip() or "自定义学校模板"
                school = str(body.get("school", "")).strip()
                b64 = body.get("content_base64", "")
                tdir = ensure_templates_dir(ws)
                tmp_docx = tdir / f"_import_{int(time.time())}.docx"
                tmp_docx.write_bytes(base64.b64decode(b64))
                try:
                    tpl = extract_template_from_docx(tmp_docx, name, school)
                finally:
                    if tmp_docx.exists():
                        tmp_docx.unlink()
                (tdir / f"{tpl['id']}.json").write_text(json.dumps(tpl, ensure_ascii=False, indent=2), encoding="utf-8")
                self._send_json({"ok": True, "template": tpl})
                return

            self._send_json({"error": "Not Found"}, HTTPStatus.NOT_FOUND)
        except Exception as e:
            self._send_json({"error": str(e)}, HTTPStatus.BAD_REQUEST)


def init_sample_workspace(workspace: Path):
    """首次运行且工作区为空时，创建贴合学校文科模板的示例文件夹与示例论文"""
    ensure_templates_dir(workspace)
    existing_majors = [d for d in workspace.iterdir() if d.is_dir() and not d.name.startswith(("_", "."))]
    if existing_majors:
        return

    samples = [
        (
            "会计学",
            "李宁集团销售成本控制问题分析",
            "待排版",
            {
                "college": "继续教育学院",
                "major": "会计学",
                "grade": "2025级",
                "student_id": "202516242201111",
                "student_name": "李XX",
                "direction": "成本控制",
                "advisor": "廖XX",
                "advisor_title": "教授",
            },
            "任务书_会计学示例.txt",
            "【本科毕业论文任务书】\n题目：李宁集团销售成本控制问题分析\n要求：按高等学历继续教育本科毕业论文（文科类）模板规范撰写并排版，包含封面、目录、中英文摘要（罗马页码）、正文（文科编号一/（一）/1.，阿拉伯页码）、仿宋五号参考文献及致谢。",
            "# 李宁集团销售成本控制问题分析\n\n"
            "## 摘要\n\n"
            "随着社会主义市场经济的不断发展，体育用品企业之间的竞争日趋激烈。本文以李宁集团为研究对象，结合2021—2024年财务数据，从销售费用占比、渠道结构与广告宣传投入三个维度系统分析其销售成本控制现状及存在的问题，并提出优化门店布局、完善物流配送与精细化投放宣传预算等改进对策，以期为同行业企业提升成本管理水平提供参考。\n\n"
            "关键词：销售成本 营业利润 成本控制\n\n"
            "## English Title\nSales Cost Control of Li Ning Group\n\n"
            "## Abstract\n\n"
            "With the continuous development of the socialist market economy, competition among sportswear enterprises has become increasingly intense. Taking Li Ning Group as the research subject, this paper examines its sales cost structure, identifies major issues in channel layout and promotional spending, and proposes targeted optimization strategies to improve operating profitability.\n\n"
            "Keywords: Cost of Sales; Operating Profit; Cost Control\n\n"
            "## 一、引言\n\n"
            "### （一）研究背景与意义\n\n"
            "#### 1.研究背景\n\n"
            "在社会经济飞速发展的今天，我国体育用品产业迅速扩张，但销售渠道维护与品牌营销投入也给企业带来了较大的成本压力[1]。如何在保障市场份额的前提下科学控制销售成本，成为企业高质量发展的核心议题。\n\n"
            "#### 2.研究意义\n\n"
            "本文以国内代表性体育品牌李宁集团为案例，深入剖析其销售成本构成与管控机制，既丰富了企业销售成本控制的案例研究，也为体育用品行业优化费用结构提供实践借鉴[2]。\n\n"
            "## 二、李宁集团销售成本控制现状与问题\n\n"
            "### （一）销售费用结构对比\n\n"
            "表1 销售成本主要构成与占比示意\n\n"
            "| 成本项目 | 2022年占比 | 2023年占比 | 同比变动 |\n"
            "| :--- | :---: | :---: | :---: |\n"
            "| 广告及市场推广费 | 8.8% | 9.4% | +0.6% |\n"
            "| 渠道及门店运营费 | 14.2% | 15.1% | +0.9% |\n"
            "| 物流及仓储配送费 | 5.1% | 4.8% | -0.3% |\n\n"
            "## 参考文献\n\n"
            "[1]李涛.Y公司成本管理与控制[J].财务与会计,2022(4):45-48.\n"
            "[2]王云云.销售企业成本费用管理与内控策略[J].理财:收藏,2023(7):75-77.\n\n"
            "## 致谢\n\n"
            "在撰写这篇论文的过程中，衷心感谢指导教师在选题、框架设计与修改定稿过程中的悉心指导，也感谢家人与同学一直以来的鼓励与支持。\n",
        ),
        (
            "汉语言文学",
            "宋代笔记小说中的市井空间与日常叙事研究",
            "收集文献",
            {"college": "继续教育学院", "major": "汉语言文学"},
            "开题与文献清单.txt",
            "【开题资料】重点文献：《东京梦华录》《梦粱录》《夷坚志》及相关现代研究论文。",
            "# 宋代笔记小说中的市井空间与日常叙事研究\n\n## 摘要\n\n待补充中文摘要。\n\n关键词：宋代笔记 市井空间 日常叙事\n",
        ),
    ]

    for major, paper, status, cover, mat_name, mat_text, draft_text in samples:
        pdir = workspace / major / paper
        (pdir / "materials").mkdir(parents=True, exist_ok=True)
        (pdir / "output").mkdir(parents=True, exist_ok=True)
        (pdir / "materials" / mat_name).write_text(mat_text, encoding="utf-8")
        (pdir / "draft.md").write_text(draft_text, encoding="utf-8")
        meta = read_paper_meta(pdir, major)
        meta["status"] = status
        meta["cover"].update(cover)
        write_paper_meta(pdir, meta)


def main():
    parser = argparse.ArgumentParser(description="本地论文工作台服务")
    parser.add_argument("--workspace", help="自定义本地工作区根目录路径")
    parser.add_argument("--host", help="监听地址（默认 127.0.0.1）")
    parser.add_argument("--port", type=int, help="监听端口（默认 8765）")
    parser.add_argument("--no-browser", action="store_true", help="启动时不自动打开浏览器")
    args = parser.parse_args()

    cfg = load_config()
    changed = False
    if args.workspace:
        cfg["workspace_dir"] = str(Path(args.workspace).expanduser())
        changed = True
    if args.host:
        cfg["host"] = args.host
        changed = True
    if args.port:
        cfg["port"] = args.port
        changed = True
    if changed:
        save_config(cfg)

    ws = Path(cfg["workspace_dir"]).expanduser()
    ws.mkdir(parents=True, exist_ok=True)
    init_sample_workspace(ws)

    host = cfg.get("host", "127.0.0.1")
    port = int(cfg.get("port", 8765))
    url = f"http://{host}:{port}"

    try:
        httpd = ThreadingHTTPServer((host, port), WorkbenchHandler)
    except OSError:
        print(f"服务已在运行：{url}，正在为您打开浏览器...")
        if not args.no_browser:
            webbrowser.open(url)
        return
    print(f"论文工作台已启动：{url}")
    print(f"当前本地数据目录：{ws.resolve()}")
    print("按 Ctrl+C 停止服务。")

    if not args.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()

    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止。")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
