"""Flask Web 入口：上传 → 选汇总页/重量格 → 改重量重算 → 导出。"""

from __future__ import annotations

import json
import os
import uuid
from typing import Dict, List

from flask import (Flask, abort, flash, redirect, render_template, request,
                   send_file, send_from_directory, url_for)
from werkzeug.utils import secure_filename

from . import formula as F
from .analyze import (AnalysisResult, Key, RecalcEvalError, analyze, loc,
                      recalc, trial_recalc)
from .exporter import export
from .sessions import REGISTRY, parse_token

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUNTIME_DIR = os.environ.get("APP_RUNTIME", os.path.join(BASE_DIR, "..", "runtime"))
UPLOAD_DIR = os.path.join(RUNTIME_DIR, "uploads")
JOB_DIR = os.path.join(RUNTIME_DIR, "jobs")
EXPORT_DIR = os.path.join(RUNTIME_DIR, "exports")
SAMPLE_DIR = os.path.join(BASE_DIR, "..", "samples", "generated")
MAX_MB = 20

for d in (UPLOAD_DIR, JOB_DIR, EXPORT_DIR):
    os.makedirs(d, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("APP_SECRET", "dev-secret-change-me")
app.config["MAX_CONTENT_LENGTH"] = MAX_MB * 1024 * 1024

KIND_LABEL = {
    "unsupported": "不支持的公式",
    "broken": "断链引用",
    "circular": "循环引用",
    "data": "数据问题",
}


def _job_path(job_id: str) -> str:
    return os.path.join(JOB_DIR, f"{job_id}.json")


def save_job(job_id: str, result: AnalysisResult) -> None:
    with open(_job_path(job_id), "w", encoding="utf-8") as fh:
        json.dump({"id": job_id, "generation": result.generation,
                   "result": result.to_dict()},
                  fh, ensure_ascii=False, indent=1)


def load_job(job_id: str) -> AnalysisResult:
    path = _job_path(job_id)
    if not os.path.exists(path):
        abort(404, description="任务不存在或已过期")
    with open(path, "r", encoding="utf-8") as fh:
        data = json.load(fh)
    result = AnalysisResult.from_dict(data["result"])
    # 代次以任务文件顶层为准；兼容历史任务文件（无该字段时视为第 1 代）
    result.generation = int(data.get("generation", result.generation or 1))
    return result


def next_generation(job_id: str) -> int:
    """读取任务当前代次并 +1（首次分析从 1 开始）。"""
    path = _job_path(job_id)
    if not os.path.exists(path):
        return 1
    try:
        with open(path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return int(data.get("generation", 1)) + 1
    except (json.JSONDecodeError, ValueError):
        return 1


def parse_coord(text: str) -> str:
    text = text.strip().upper().replace("$", "")
    if not text:
        raise ValueError("坐标为空")
    m = F._CELL_RE.match(text)
    if not m:
        raise ValueError(f"{text!r} 不是合法的 A1 坐标（如 B2、C10）")
    coord = f"{m.group(1)}{m.group(2)}"
    if F.col_to_index(m.group(1)) > F.MAX_COL or int(m.group(2)) > F.MAX_ROW:
        raise ValueError(f"{text} 超出工作表范围")
    return coord


def parse_weight_input(text: str, default_sheet: str) -> List[Key]:
    keys: List[Key] = []
    for line in text.replace("，", ",").replace("；", "\n").replace(";", "\n").splitlines():
        line = line.strip()
        if not line:
            continue
        if "!" in line:
            sheet, coord = line.rsplit("!", 1)
            sheet = sheet.strip().strip("'")
        else:
            sheet, coord = default_sheet, line
        keys.append((sheet, parse_coord(coord)))
    # 去重保序
    seen = set()
    uniq = []
    for k in keys:
        if k not in seen:
            seen.add(k)
            uniq.append(k)
    return uniq


@app.get("/")
def index():
    jobs = []
    for name in sorted(os.listdir(JOB_DIR), reverse=True)[:10]:
        if name.endswith(".json"):
            try:
                with open(os.path.join(JOB_DIR, name), encoding="utf-8") as fh:
                    d = json.load(fh)
                r = d["result"]
                jobs.append({
                    "id": d["id"],
                    "summary": r["summary_sheet"],
                    "blocked": any(p["kind"] in ("unsupported", "broken",
                                                 "circular", "data")
                                   for p in r["problems"]),
                    "problems": len(r["problems"]),
                })
            except (json.JSONDecodeError, KeyError):
                continue
    samples = []
    if os.path.isdir(SAMPLE_DIR):
        samples = sorted(f for f in os.listdir(SAMPLE_DIR) if f.endswith(".xlsx"))
    return render_template("index.html", jobs=jobs, samples=samples)


@app.post("/upload")
def upload():
    f = request.files.get("file")
    if not f or not f.filename:
        flash("请先选择一个 .xlsx 文件", "error")
        return redirect(url_for("index"))
    if not f.filename.lower().endswith(".xlsx"):
        flash("仅支持 .xlsx 格式（请在 Excel 中另存为 xlsx 后上传）", "error")
        return redirect(url_for("index"))
    job_id = uuid.uuid4().hex[:12]
    safe = secure_filename(f.filename) or "workbook.xlsx"
    path = os.path.join(UPLOAD_DIR, f"{job_id}_{safe}")
    f.save(path)
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
    except Exception as exc:  # noqa: BLE001
        os.remove(path)
        flash(f"无法读取该 xlsx 文件：{exc}", "error")
        return redirect(url_for("index"))
    return render_template("setup.html", job_id=job_id,
                           filename=f.filename, sheets=names)


@app.post("/analyze/<job_id>")
def do_analyze(job_id):
    summary = request.form.get("summary_sheet", "").strip()
    weight_text = request.form.get("weight_cells", "")
    uploads = [n for n in os.listdir(UPLOAD_DIR) if n.startswith(job_id + "_")]
    if not uploads:
        abort(404, description="上传文件已不存在")
    source_path = os.path.join(UPLOAD_DIR, uploads[0])
    try:
        weight_keys = parse_weight_input(weight_text, summary)
    except ValueError as exc:
        flash(f"重量格坐标有误：{exc}", "error")
        return redirect(url_for("index"))
    if not weight_keys:
        flash("请至少指定一个可改的重量格", "error")
        return redirect(url_for("index"))
    # 重新分析即进入新代次：旧页签的试算状态全部作废，需重新打开任务
    generation = next_generation(job_id)
    result = analyze(source_path, summary, weight_keys, generation=generation)
    save_job(job_id, result)
    REGISTRY.drop_job(job_id)
    return redirect(url_for("job_view", job_id=job_id))


@app.get("/jobs/<job_id>")
def job_view(job_id):
    result = load_job(job_id)
    blocked = result.has_blocking()
    weights = []
    for k in result.weight_keys:
        info = result.cells.get(k)
        weights.append({
            "key": loc(k), "coord": k[1], "sheet": k[0],
            "current": result.values.get(k, info.value if info else None),
        })
    affected = []
    for k in result.affected:
        info = result.cells[k]
        affected.append({
            "key": loc(k), "coord": k[1], "sheet": k[0],
            "formula": info.formula,
            "current": result.values.get(k),
        })
    return render_template(
        "job.html",
        job_id=job_id,
        r=result,
        blocked=blocked,
        kind_label=KIND_LABEL,
        weights=weights,
        affected=affected,
        generation=result.generation,
        initial=json.dumps({loc(k): result.values.get(k) for k in result.weight_keys},
                           ensure_ascii=False),
        initial_results=json.dumps(
            {loc(k): result.values.get(k) for k in result.affected},
            ensure_ascii=False),
    )


def _read_new_weights(result: AnalysisResult) -> Dict[Key, float]:
    new: Dict[Key, float] = {}
    for k in result.weight_keys:
        raw = request.form.get("w_" + loc(k), "").strip()
        if raw == "":
            new[k] = float(result.values.get(k, 0) or 0)
            continue
        try:
            val = float(raw)
        except ValueError:
            raise ValueError(f"{loc(k)} 的新重量 {raw!r} 不是数字")
        if val < 0:
            raise ValueError(f"{loc(k)} 的新重量不能为负数")
        new[k] = val
    return new


def _is_ajax() -> bool:
    return request.headers.get("X-Requested-With") == "XMLHttpRequest"


def _json_error(status: int, message: str, **extra):
    from flask import jsonify
    payload = {"ok": False, "error": message}
    payload.update(extra)
    return jsonify(payload), status


@app.post("/jobs/<job_id>/recalc")
def do_recalc(job_id):
    result = load_job(job_id)
    if result.has_blocking():
        if _is_ajax():
            return _json_error(409, "该任务存在阻断性问题，请先处理后再重算")
        flash("该任务存在阻断性问题，请先处理后再重算", "error")
        return redirect(url_for("job_view", job_id=job_id))
    try:
        new_weights = _read_new_weights(result)
    except ValueError as exc:
        if _is_ajax():
            return _json_error(400, f"重算失败：{exc}")
        flash(f"重算失败：{exc}", "error")
        return redirect(url_for("job_view", job_id=job_id))

    is_ajax = _is_ajax()
    token = request.form.get("session", "").strip()
    session = REGISTRY.get(token) if token else None

    # 代次校验：任务重新分析后，旧页签必须提示重新打开任务。
    # 旧内存会话可能已被清理，因此解析 token 自带的 (job, generation)；
    # 内存会话仍在时再以其代次兜底，覆盖伪造/损坏 token 的情况。
    embedded = parse_token(token) if token else None
    stale = (embedded is not None
             and (embedded[0] != job_id or embedded[1] != result.generation))
    if not stale and session is not None and session.generation != result.generation:
        stale = True
    if stale:
        if is_ajax:
            return _json_error(409, "任务已重新分析，请重新打开任务页后再试算",
                               stale=True)
        flash("任务已重新分析，请重新打开任务页", "error")
        return redirect(url_for("job_view", job_id=job_id))

    try:
        if session is None:
            # 页签首次完整试算：建立会话（全部公式格按源簿重量完整求值一次），
            # 再套用本次提交的整组重量；首算响应回传完整 live 结果。
            session = REGISTRY.open_for(job_id, result)
            first = True
            full_count = len(session.state.values)
            new_state, eval_order, _delta = trial_recalc(
                result, session.state, new_weights)
            session.state = new_state
            REGISTRY.save(session)
            results = {loc(k): new_state.values.get(k) for k in result.affected}
            # 首算计入“完整求值一次”；若提交重量与源簿不同，再加上本轮增量格数
            evaluated = full_count + len(eval_order)
        else:
            # 连续试算：从上次成功的重量与结果接着算，只回传变化的格
            first = False
            new_state, eval_order, delta = trial_recalc(
                result, session.state, new_weights)
            session.state = new_state
            REGISTRY.save(session)
            results = {loc(k): v for k, v in delta.items()}
            evaluated = len(eval_order)
    except RecalcEvalError as exc:
        # 试算失败：指出出错格，保留上次成功结果（会话状态未被修改）
        if is_ajax:
            return _json_error(422, f"重算失败：{exc}",
                               error_cell=exc.location)
        flash(f"重算失败：{exc}", "error")
        return redirect(url_for("job_view", job_id=job_id))
    except ValueError as exc:
        if is_ajax:
            return _json_error(409, str(exc), stale=True)
        flash(str(exc), "error")
        return redirect(url_for("job_view", job_id=job_id))

    payload = {
        "ok": True,
        "first": first,
        "session": session.token,
        "generation": result.generation,
        "weights": {loc(k): v for k, v in session.state.weights.items()},
        "results": results,
        "evaluated": evaluated,
        "changed_cells": len(results),
    }
    if is_ajax:
        from flask import jsonify
        return jsonify(payload)
    # 无 JS 备用：始终走完整重算，渲染完整结果页
    values = recalc(result, new_weights)
    fallback = {
        "weights": {loc(k): v for k, v in new_weights.items()},
        "results": {loc(k): v for k, v in values.items()},
    }
    return render_template("recalc.html", job_id=job_id, payload=fallback)


@app.post("/jobs/<job_id>/export")
def do_export(job_id):
    result = load_job(job_id)
    if result.has_blocking():
        flash("存在循环、断链或不支持的公式，本次导出已退回（详见问题清单）", "error")
        return redirect(url_for("job_view", job_id=job_id))
    # 旧页签在任务重新分析后不允许导出，提示重新打开任务
    gen = request.form.get("generation", "").strip()
    if gen and gen.isdigit() and int(gen) != result.generation:
        flash("任务已重新分析，请重新打开任务页后再导出", "error")
        return redirect(url_for("job_view", job_id=job_id))
    try:
        new_weights = _read_new_weights(result)
    except ValueError as exc:
        flash(str(exc), "error")
        return redirect(url_for("job_view", job_id=job_id))
    out_name = f"复称导出_{job_id}.xlsx"
    out_path = os.path.join(EXPORT_DIR, out_name)
    try:
        export(result, new_weights, out_path)
    except (ValueError, F.EvalError) as exc:
        flash(f"导出失败：{exc}", "error")
        return redirect(url_for("job_view", job_id=job_id))
    return send_file(out_path, as_attachment=True, download_name=out_name)


@app.get("/samples/<path:filename>")
def sample_file(filename):
    return send_from_directory(os.path.abspath(SAMPLE_DIR), filename,
                               as_attachment=True)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "8000")))
