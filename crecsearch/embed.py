"""Embedding model wrapper (the only module that imports sentence_transformers / torch).

The model library is imported inside `Embedder.__init__`, so importing this module (or the
indexer) costs nothing on machines that only search or only download.
"""
from __future__ import annotations

import os
from pathlib import Path

import numpy as np


class ModelNotInstalled(RuntimeError):
    """The embedding model (or its library) isn't on this machine, and nothing may download it.

    On the server the model is baked into the image at build time; if that download failed
    the image is built without it (see deploy/fetch-model.py and docs/record-search.md).
    """

    def __init__(self, model_id: str):
        super().__init__(
            f"Search model not installed: {model_id}. On the server, rebuild the image with "
            "update.sh after fixing the model download (see \"Search model\" in "
            "docs/record-search.md); on the Mac, run pip install -e \".[search]\".")
        self.model_id = model_id


def _offline() -> bool:
    return os.environ.get("HF_HUB_OFFLINE", "").strip().lower() in ("1", "true", "yes", "on")


def _cached(model_id: str) -> bool:
    """True if `model_id` is a local folder or is in the Hugging Face cache (or we can't tell)."""
    if Path(model_id).is_dir():
        return True
    try:
        from huggingface_hub import try_to_load_from_cache
    except ImportError:
        return True  # can't tell; let the load itself decide
    return any(isinstance(try_to_load_from_cache(model_id, name), str)
               for name in ("modules.json", "config.json"))


def _normalise(v: np.ndarray, dims: int) -> np.ndarray:
    v = np.asarray(v, dtype=np.float32)
    if v.ndim == 1:
        v = v[None, :]
    v = v[:, :dims]
    norms = np.linalg.norm(v, axis=1, keepdims=True)
    norms[norms == 0] = 1.0
    return (v / norms).astype(np.float32)


def quantize(v: np.ndarray) -> np.ndarray:
    """float vectors (L2-normalised) to int8: round(v * 127), clipped to [-127, 127]."""
    return np.clip(np.round(np.asarray(v, dtype=np.float32) * 127), -127, 127).astype(np.int8)


class Embedder:
    """A sentence-transformers model giving L2-normalised float32 vectors cut to `dims`.

    Uses the model's own query and document prompts (`encode_query` / `encode_document`,
    or `encode(prompt_name="query"/"document")` on older sentence-transformers).
    `device` None lets sentence-transformers choose (MPS on a Mac, CUDA, else CPU).
    """

    def __init__(self, model_id: str, dims: int, device: str | None = None):
        try:
            from sentence_transformers import SentenceTransformer
        except ImportError:
            raise ModelNotInstalled(model_id) from None
        if _offline() and not _cached(model_id):
            raise ModelNotInstalled(model_id)

        self.model_id = model_id
        self.dims = dims
        self.model = SentenceTransformer(model_id, device=device, truncate_dim=dims)

    def _encode(self, texts: list[str], kind: str) -> np.ndarray:
        method = getattr(self.model, f"encode_{kind}", None)
        if callable(method):
            return method(texts, convert_to_numpy=True)
        return self.model.encode(texts, prompt_name=kind, convert_to_numpy=True)

    def documents(self, texts: list[str]) -> np.ndarray:
        if not texts:
            return np.zeros((0, self.dims), dtype=np.float32)
        return _normalise(self._encode(list(texts), "document"), self.dims)

    def query(self, text: str) -> np.ndarray:
        return _normalise(self._encode([text], "query"), self.dims)[0]
