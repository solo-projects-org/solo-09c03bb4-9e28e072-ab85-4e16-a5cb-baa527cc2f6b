"""连续试算 Web 流程：首算全量、后续增量差值、失败保留、重新分析后旧页签失效。"""

import io
import os

import pytest

from app import web
from app.sessions import REGISTRY

SAMPLES = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "samples", "generated")
NORMAL = os.path.join(SAMPLES, "sample_fabric_rolls.xlsx")
SHARED = os.path.join(SAMPLES, "sample_shared_formula.xlsx")


@pytest.fixture()
def client(tmp_path, monkeypatch):
    REGISTRY.clear()
    for name in ("JOB_DIR", "UPLOAD_DIR", "EXPORT_DIR"):
        target = str(tmp_path / name.lower())
        os.makedirs(target, exist_ok=True)
        monkeypatch.setattr(web, name, target)
    web.app.config["TESTING"] = True
    return web.app.test_client()


def _upload_analyze(client, path, weights="明细!C2\n明细!C3\n明细!C4"):
    with open(path, "rb") as fh:
        client.post("/upload",
                    data={"file": (fh, os.path.basename(path))},
                    content_type="multipart/form-data")
    job_id = os.listdir(web.UPLOAD_DIR)[0].split("_")[0]
    client.post(f"/analyze/{job_id}", data={
        "summary_sheet": "布卷验收汇总", "weight_cells": weights})
    return job_id


def _recalc(client, job_id, data, token=""):
    body = dict(data)
    if token:
        body["session"] = token
    return client.post(f"/jobs/{job_id}/recalc", data=body,
                       headers={"X-Requested-With": "XMLHttpRequest"})


def test_first_trial_returns_full_results_and_session(client):
    job_id = _upload_analyze(client, NORMAL)
    r = _recalc(client, job_id, {
        "w_明细!C2": "27.6", "w_明细!C3": "30.4", "w_明细!C4": "18.9"})
    payload = r.get_json()
    assert payload["ok"] and payload["first"] is True
    assert payload["session"]
    # 首算回传完整 live 结果（10 个联动公式格）
    assert len(payload["results"]) == 10
    assert payload["evaluated"] >= 10
    net = 27.6 - 1.2
    assert payload["results"]["布卷验收汇总!E2"] == pytest.approx(
        net * 1000 * 1.085 / 100)


def test_second_trial_returns_only_changed_cells(client):
    job_id = _upload_analyze(client, NORMAL)
    p1 = _recalc(client, job_id, {
        "w_明细!C2": "27.6", "w_明细!C3": "30.4", "w_明细!C4": "18.9"}).get_json()
    token = p1["session"]
    # 第二轮只改第 2 卷
    p2 = _recalc(client, job_id, {
        "w_明细!C2": "27.6", "w_明细!C3": "33.0", "w_明细!C4": "18.9"}, token).get_json()
    assert p2["first"] is False and p2["session"] == token
    # 只回传变化格：第 2 卷链路 + 合计，且远少于完整结果
    assert 0 < len(p2["results"]) < len(p1["results"])
    assert "布卷验收汇总!E3" in p2["results"]
    assert "布卷验收汇总!E2" not in p2["results"]  # 第 1 卷未变
    assert p2["evaluated"] < p1["evaluated"]


def test_trial_failure_keeps_last_results_and_reports_cell(client):
    job_id = _upload_analyze(
        client, SHARED,
        weights="明细!C2\n明细!C3\n参数!B2")
    p1 = _recalc(client, job_id, {
        "w_明细!C2": "25.6", "w_明细!C3": "30.4", "w_参数!B2": "1"}).get_json()
    token = p1["session"]
    good_e2 = p1["results"]["布卷验收汇总!E2"]
    # 触发除零
    r = _recalc(client, job_id, {
        "w_明细!C2": "25.6", "w_明细!C3": "30.4", "w_参数!B2": "0"}, token)
    err = r.get_json()
    assert r.status_code == 422 and err["ok"] is False
    assert err["error_cell"].startswith("布卷验收汇总!")
    # 会话仍是上次成功状态：用同 token 正常试算可接着算
    p3 = _recalc(client, job_id, {
        "w_明细!C2": "25.6", "w_明细!C3": "30.4", "w_参数!B2": "1"}, token).get_json()
    assert p3["ok"] and p3["session"] == token
    assert p3["results"].get("布卷验收汇总!E2", good_e2) == pytest.approx(good_e2)


def test_reanalysis_invalidates_old_tab(client):
    job_id = _upload_analyze(client, NORMAL)
    p1 = _recalc(client, job_id, {
        "w_明细!C2": "27.6", "w_明细!C3": "30.4", "w_明细!C4": "18.9"}).get_json()
    old_token = p1["session"]
    assert old_token.endswith(f":{job_id}:1")
    # 重新分析同一任务（代次 +1），旧内存会话被清理
    client.post(f"/analyze/{job_id}", data={
        "summary_sheet": "布卷验收汇总",
        "weight_cells": "明细!C2\n明细!C3\n明细!C4"})
    result = web.load_job(job_id)
    assert result.generation == 2
    # 旧页签仍持有旧 token：即使内存会话已清理，也要被识别为代次过期
    r = _recalc(client, job_id, {
        "w_明细!C2": "27.6", "w_明细!C3": "30.4", "w_明细!C4": "18.9"},
        old_token)
    payload = r.get_json()
    assert r.status_code == 409 and payload["stale"] is True
    assert "重新打开" in payload["error"]
    # 不带旧 token 的新页签首次试算正常，且按新代次从头算
    fresh = _recalc(client, job_id, {
        "w_明细!C2": "27.6", "w_明细!C3": "30.4", "w_明细!C4": "18.9"}).get_json()
    assert fresh["ok"] and fresh["first"] is True
    assert fresh["session"].endswith(f":{job_id}:2")


def test_export_uses_current_weights_and_full_recalc(client):
    job_id = _upload_analyze(client, NORMAL)
    r = client.post(f"/jobs/{job_id}/export", data={
        "w_明细!C2": "27.6", "w_明细!C3": "30.4", "w_明细!C4": "18.9",
        "generation": "1"})
    assert r.status_code == 200
    wb = __import__("openpyxl").load_workbook(io.BytesIO(r.data))
    assert wb["明细"]["C2"].value == 27.6
    assert wb.calculation.fullCalcOnLoad is True


def test_export_rejects_stale_generation(client):
    job_id = _upload_analyze(client, NORMAL)
    client.post(f"/analyze/{job_id}", data={
        "summary_sheet": "布卷验收汇总",
        "weight_cells": "明细!C2\n明细!C3\n明细!C4"})  # 代次升到 2
    r = client.post(f"/jobs/{job_id}/export", data={
        "w_明细!C2": "27.6", "w_明细!C3": "30.4", "w_明细!C4": "18.9",
        "generation": "1"}, follow_redirects=True)
    assert "重新打开".encode() in r.data
    assert os.listdir(web.EXPORT_DIR) == []
