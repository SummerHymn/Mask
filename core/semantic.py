"""轻量中文语义评分插件接口（默认关闭，不引入重型推理依赖）。"""

from __future__ import annotations

from typing import Dict, Protocol


class SemanticScorer(Protocol):
    """输出表头对各业务类目的语义相似度得分（0.0 ~ 1.0）。"""

    def score(self, header: str) -> Dict[str, float]:
        ...


class NullSemanticScorer:
    """默认空实现：未加载本地 ONNX 句向量模型时返回空分，零额外开销。"""

    def score(self, header: str) -> Dict[str, float]:
        return {}
