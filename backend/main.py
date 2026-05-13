"""FastAPI app: upload, chat with ReAct agent, previews, download."""

from __future__ import annotations

import os
import re
import tempfile
import uuid
import zipfile
from pathlib import Path

from dotenv import load_dotenv
from fastapi import BackgroundTasks, FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse

import agent as agent_module
import pptx_tools

_BACKEND_DIR = Path(__file__).resolve().parent
load_dotenv(_BACKEND_DIR / ".env")

app = FastAPI(title="Conversational PPTX Editor")

origins_env = os.getenv("CORS_ORIGINS", "http://localhost:5173,http://127.0.0.1:5173")
allow_origins = [o.strip() for o in origins_env.split(",") if o.strip()]

app.add_middleware(
    CORSMiddleware,
    allow_origins=allow_origins,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# session_id -> {"base_dir", "work_dir", "preview_dir", "original_filename"}
sessions: dict[str, dict[str, str]] = {}


@app.post("/upload")
async def upload(file: UploadFile = File(...)):
    if not file.filename or not file.filename.lower().endswith(".pptx"):
        raise HTTPException(status_code=400, detail="请上传 .pptx 文件")

    session_id = uuid.uuid4().hex
    base_dir = tempfile.mkdtemp(prefix=f"pptx_{session_id}_")
    work_dir = os.path.join(base_dir, "pptx_root")
    preview_dir = os.path.join(base_dir, "previews")
    os.makedirs(work_dir, exist_ok=True)
    os.makedirs(preview_dir, exist_ok=True)

    raw_path = os.path.join(base_dir, "upload.pptx")
    content = await file.read()
    with open(raw_path, "wb") as f:
        f.write(content)

    try:
        with zipfile.ZipFile(raw_path, "r") as zf:
            zf.extractall(work_dir)
    except zipfile.BadZipFile as e:
        raise HTTPException(status_code=400, detail=f"无效的 PPTX/ZIP 文件: {e}") from e

    pptx_tools.register_session(session_id, work_dir, preview_dir)
    sessions[session_id] = {
        "base_dir": base_dir,
        "work_dir": work_dir,
        "preview_dir": preview_dir,
        "original_filename": file.filename,
    }

    previews: list[str] = []
    try:
        names = pptx_tools.render_preview(session_id)
        previews = [f"/preview/{session_id}/{n}" for n in names]
    except Exception:
        # MVP：允许在无 LibreOffice 环境下继续上传；预览稍后可为空
        pass

    return {"session_id": session_id, "previews": previews}


@app.get("/preview-index/{session_id}")
async def preview_index(session_id: str):
    """列出当前会话已生成的预览图路径（便于刷新页面后恢复左侧缩略图）。"""
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="会话不存在")
    folder = sessions[session_id]["preview_dir"]
    names = [f for f in os.listdir(folder) if f.lower().endswith(".jpg")]

    def sort_key(n: str):
        m = re.fullmatch(r"slide(\d+)\.jpg", n, flags=re.IGNORECASE)
        return int(m.group(1)) if m else n

    names.sort(key=sort_key)
    return {"previews": [f"/preview/{session_id}/{n}" for n in names]}


@app.post("/chat")
async def chat(body: dict):
    session_id = body.get("session_id")
    message = body.get("message")
    if not session_id or not isinstance(session_id, str):
        raise HTTPException(status_code=400, detail="缺少 session_id")
    if not message or not isinstance(message, str):
        raise HTTPException(status_code=400, detail="缺少 message")
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="会话不存在")

    try:
        reply = agent_module.run_agent(session_id, message.strip())
    except Exception as e:  # noqa: BLE001
        raise HTTPException(status_code=500, detail=str(e)) from e

    previews: list[str] = []
    render_note = ""
    try:
        names = pptx_tools.render_preview(session_id)
        previews = [f"/preview/{session_id}/{n}" for n in names]
    except Exception as e:  # noqa: BLE001
        render_note = f"\n（预览渲染失败：{e}）"

    return {"reply": reply + render_note if render_note else reply, "previews": previews}


@app.get("/preview/{session_id}/{filename}")
async def serve_preview(session_id: str, filename: str):
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="会话不存在")
    if not filename.lower().endswith(".jpg") or ".." in filename or "/" in filename:
        raise HTTPException(status_code=400, detail="非法文件名")

    folder = sessions[session_id]["preview_dir"]
    path = os.path.join(folder, filename)
    if not os.path.isfile(path):
        raise HTTPException(status_code=404, detail="预览不存在")

    return FileResponse(path, media_type="image/jpeg")


@app.get("/download/{session_id}")
async def download(session_id: str, background_tasks: BackgroundTasks):
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="会话不存在")

    meta = sessions[session_id]
    out = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
    out.close()
    try:
        pptx_tools.build_pptx_archive(session_id, out.name)
    except Exception as e:  # noqa: BLE001
        os.unlink(out.name)
        raise HTTPException(status_code=500, detail=str(e)) from e

    fname = meta.get("original_filename") or "edited.pptx"
    if not fname.lower().endswith(".pptx"):
        fname += ".pptx"

    background_tasks.add_task(os.unlink, out.name)
    return FileResponse(
        out.name,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        filename=fname,
    )


@app.get("/health")
async def health():
    return {"ok": True}
