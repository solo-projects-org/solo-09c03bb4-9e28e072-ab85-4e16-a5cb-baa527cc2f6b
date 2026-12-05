"""连续试算的页签会话注册表（进程内、线程安全）。

每个浏览器页签首次试算时创建一个 TrialSession：保存该页签上次成功试算的
重量、公式值与任务分析代次（generation）。任务重新分析后 generation 增加，
旧页签携带的代次不再匹配，接口返回“请重新打开任务”，新页签则按新设置
从头试算。服务重启后注册表为空，页签下一次试算会自动重新建立首算状态。

会话 token 自带 ``job_id`` 与 ``generation``（格式 ``<uuid>:<job>:<gen>``），
因此即使任务重新分析后内存会话已被清理，旧页签拿来的 token 仍能被识别为
“代次过期”，而不会被误当成一个全新页签。
"""

from __future__ import annotations

import threading
import uuid
from dataclasses import dataclass
from typing import Dict, Optional, Tuple

from .analyze import AnalysisResult, RecalcState, initial_state


@dataclass
class TrialSession:
    token: str
    job_id: str
    generation: int
    state: RecalcState


def make_token(job_id: str, generation: int) -> str:
    return f"{uuid.uuid4().hex}:{job_id}:{generation}"


def parse_token(token: str) -> Optional[Tuple[str, int]]:
    """返回 (job_id, generation)；非法 token 返回 None。"""
    if not token or token.count(":") != 2:
        return None
    _raw, job_id, gen_text = token.split(":", 2)
    try:
        return job_id, int(gen_text)
    except ValueError:
        return None


class SessionRegistry:
    def __init__(self, max_sessions: int = 2000) -> None:
        self._sessions: Dict[str, TrialSession] = {}
        self._lock = threading.RLock()
        self._max = max_sessions

    def get(self, token: str) -> Optional[TrialSession]:
        if not token:
            return None
        with self._lock:
            return self._sessions.get(token)

    def open_for(self, job_id: str, result: AnalysisResult) -> TrialSession:
        """按当前分析结果建立首算状态（页签首次完整试算）。"""
        state = initial_state(result, result.generation)
        token = make_token(job_id, result.generation)
        session = TrialSession(token=token, job_id=job_id,
                               generation=result.generation, state=state)
        with self._lock:
            self._sessions[token] = session
            # 简单容量保护：超出后丢弃最早的会话
            if len(self._sessions) > self._max:
                oldest = next(iter(self._sessions))
                self._sessions.pop(oldest, None)
        return session

    def save(self, session: TrialSession) -> None:
        with self._lock:
            self._sessions[session.token] = session

    def drop_job(self, job_id: str) -> None:
        """任务重新分析后清理该任务的全部旧页签会话。"""
        with self._lock:
            for token in [t for t, s in self._sessions.items()
                          if s.job_id == job_id]:
                self._sessions.pop(token, None)

    def clear(self) -> None:
        with self._lock:
            self._sessions.clear()


REGISTRY = SessionRegistry()
