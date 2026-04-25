#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os, uuid, shutil, tempfile
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from typing import Dict, Any
from concurrent.futures import ThreadPoolExecutor
from match_core import match_files

app = FastAPI()

# 允许跨域（因为前端可能用 file:// 打开）
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

tasks: Dict[str, Dict[str, Any]] = {}
executor = ThreadPoolExecutor(max_workers=2)

@app.get("/")
async def root():
    return {"status": "running"}

@app.post("/match")
async def start_match(file_a: UploadFile = File(...), file_b: UploadFile = File(...), mapping: UploadFile = File(...)):
    task_id = str(uuid.uuid4())
    tmp_dir = tempfile.mkdtemp(prefix="match_")
    try:
        path_a = os.path.join(tmp_dir, file_a.filename)
        path_b = os.path.join(tmp_dir, file_b.filename)
        path_mapping = os.path.join(tmp_dir, mapping.filename)
        for path, up in [(path_a, file_a), (path_b, file_b), (path_mapping, mapping)]:
            with open(path, "wb") as f:
                f.write(await up.read())
        tasks[task_id] = {"status": "processing", "current": 0, "total": 0, "result_file": None, "tmp_dir": tmp_dir}
        def progress_cb(current, total):
            if task_id in tasks:
                tasks[task_id]["current"] = current
                tasks[task_id]["total"] = total
        def run():
            try:
                out = match_files(path_a, path_b, path_mapping, output_dir=tmp_dir, progress_callback=progress_cb)
                tasks[task_id]["status"] = "completed"
                tasks[task_id]["result_file"] = out
            except Exception as e:
                tasks[task_id]["status"] = "error"
                tasks[task_id]["message"] = str(e)
        executor.submit(run)
        return JSONResponse({"task_id": task_id})
    except Exception as e:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        raise HTTPException(500, detail=str(e))

@app.get("/status/{task_id}")
async def get_status(task_id: str):
    t = tasks.get(task_id)
    if not t: raise HTTPException(404, "任务不存在")
    return {"status": t["status"], "current": t.get("current",0), "total": t.get("total",0), "message": t.get("message","")}

@app.get("/download/{task_id}")
async def download_result(task_id: str):
    t = tasks.get(task_id)
    if not t: raise HTTPException(404, "任务不存在")
    if t["status"] != "completed": raise HTTPException(400, "任务未完成")
    path = t["result_file"]
    if not os.path.exists(path): raise HTTPException(404, "文件不存在")
    return FileResponse(path, filename=os.path.basename(path))

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8001)