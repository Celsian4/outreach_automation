"""Embedding model wrapper (the only module that imports sentence_transformers / torch).

The model library is imported inside `Embedder.__init__`, so importing this module (or the
indexer) costs nothing on machines that only search or only download.
"""
from __future__ import annotations

import os
from pathlib import Path

import numpy as np

from crecsearch.config import DEFAULTS


class ModelNotInstalled(RuntimeError):
    """The embedding model (or its library) isn't on this machine, and nothing may download it.

    On the server the model is baked into the image at build time; if that download failed
    the image is built without it (see deploy/fetch-model.py and crecsearch/README.md).
    """

    def __init__(self, model_id: str):
        super().__init__(
            f"Search model not installed: {model_id}. On the server, rebuild the image with "
            "update.sh after fixing the model download (see \"Search model\" in "
            "crecsearch/README.md); on the Mac, run pip install -e \"./crecsearch[embed]\".")
        self.model_id = model_id


def _offline() -> bool:
    return os.environ.get("HF_HUB_OFFLINE", "").strip().lower() in ("1", "true", "yes", "on")


def _cached(model_id: str, revision: str | None = None) -> bool:
    """True if `model_id` (at `revision`) is a local folder or is in the Hugging Face cache (or
    we can't tell)."""
    if Path(model_id).is_dir():
        return True
    try:
        from huggingface_hub import try_to_load_from_cache
    except ImportError:
        return True  # can't tell; let the load itself decide
    return any(isinstance(try_to_load_from_cache(model_id, name, revision=revision), str)
               for name in ("modules.json", "config.json"))


# Per model: load options and the prompt names for our "query" and "document" kinds. Google's
# EmbeddingGemma 2 is multimodal; `config_kwargs` drops its vision and audio encoders, leaving
# the 270M text model, and its retrieval prompts are "SearchQuery" (`task: search result |
# query: ...`) and "Document" (`title: none | text: ...`). Other models use their own defaults.
_MODELS: dict[str, tuple[dict, dict[str, str]]] = {
    "google/embeddinggemma-2": ({"config_kwargs": {"vision_config": None, "audio_config": None}},
                                {"query": "SearchQuery", "document": "Document"}),
}


def _default_device() -> str:
    """The device sentence-transformers picks when none is given: mps, cuda or cpu."""
    try:
        import torch
        if torch.backends.mps.is_available():
            return "mps"
        if torch.cuda.is_available():
            return "cuda"
    except Exception:
        pass
    return "cpu"


def _half(dtype: str, device: str | None) -> bool:
    """True when the model should load in float16: asked for, or "auto" on mps/cuda."""
    if dtype == "auto":
        return (device or _default_device()).split(":")[0] in ("mps", "cuda")
    return dtype == "float16"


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


def token_batches(lengths: list[int], budget: int, cap: int) -> list[list[int]]:
    """Indexes of texts grouped into batches by a token budget: longest first, each batch as
    many as fit `budget` at its longest text's length (padding makes every text in a batch that
    long), at most `cap`, at least one. Long OCR outliers end up in small batches together
    instead of padding a whole batch of short passages to their length."""
    order = sorted(range(len(lengths)), key=lambda i: -lengths[i])
    out, i = [], 0
    while i < len(order):
        n = max(1, min(cap, budget // max(1, lengths[order[i]])))
        out.append(order[i:i + n])
        i += n
    return out


class Embedder:
    """A sentence-transformers model giving L2-normalised float32 vectors cut to `dims`.

    Uses the model's query and document prompts (`encode_query` / `encode_document`, with the
    prompt names `_MODELS` gives, or `encode(prompt_name=...)` on older sentence-transformers).
    `device` None lets sentence-transformers choose (MPS on a Mac, CUDA, else CPU). `revision`
    (a Hugging Face commit hash; None or empty: the latest) pins the model's files. `dtype`
    ("auto": float16 on mps/cuda, float32 on cpu; or "float32" / "float16") and `batch` (passages
    per model call when embedding documents) are the index-build settings embed_dtype and
    embed_batch. With `tokens` above 0 (setting embed_tokens) document batches are made by
    that token budget instead (`token_batches`, at most `batch` passages each). On mps and
    cuda `documents` encodes `clear_every` passages at a time (setting
    embed_clear_every) and empties the GPU cache after each group: sentence-transformers on MPS
    otherwise keeps memory from every batch and runs out; the vectors are the same.
    """

    def __init__(self, model_id: str, dims: int, device: str | None = None,
                 revision: str | None = None, dtype: str = DEFAULTS["embed_dtype"],
                 batch: int = int(DEFAULTS["embed_batch"]),
                 clear_every: int = int(DEFAULTS["embed_clear_every"]),
                 tokens: int = int(DEFAULTS["embed_tokens"])):
        revision = revision or None
        try:
            from sentence_transformers import SentenceTransformer
        except ImportError:
            raise ModelNotInstalled(model_id) from None
        if _offline() and not _cached(model_id, revision):
            raise ModelNotInstalled(model_id)

        self.model_id = model_id
        self.dims = dims
        options, self.prompts = _MODELS.get(model_id, ({}, {}))
        self.batch = batch
        self.tokens = max(0, int(tokens))
        self.clear_every = max(1, int(clear_every))
        self.device = (device or _default_device()).split(":")[0]
        kwargs = dict(options)
        if _half(dtype, device):
            kwargs["model_kwargs"] = {**kwargs.get("model_kwargs", {}), "torch_dtype": "float16"}
        if revision:
            kwargs["revision"] = revision
        self.model = SentenceTransformer(model_id, device=device, truncate_dim=dims, **kwargs)

    def _encode(self, texts: list[str], kind: str, batch: int | None = None) -> np.ndarray:
        prompt = self.prompts.get(kind)
        extra = {"batch_size": batch or self.batch} if kind == "document" else {}
        method = getattr(self.model, f"encode_{kind}", None)
        if callable(method):
            if prompt:
                return method(texts, prompt_name=prompt, convert_to_numpy=True, **extra)
            return method(texts, convert_to_numpy=True, **extra)
        return self.model.encode(texts, prompt_name=prompt or kind, convert_to_numpy=True, **extra)

    def _lengths(self, texts: list[str]) -> list[int]:
        """Tokens per text, by the model's tokenizer (characters / 4 without one)."""
        tok = getattr(self.model, "tokenizer", None)
        longest = getattr(self.model, "max_seq_length", None) or 10 ** 9  # (the model truncates)
        try:
            ids = tok(texts, add_special_tokens=True)["input_ids"]
            return [max(1, min(len(x), longest)) for x in ids]
        except Exception:  # none, or a processor that wants other arguments: estimate
            return [max(1, min(len(t) // 4, longest)) for t in texts]

    def _budgeted(self, texts: list[str]) -> np.ndarray:
        out: list[np.ndarray | None] = [None] * len(texts)
        since_clear = 0
        for batch in token_batches(self._lengths(texts), self.tokens, self.batch):
            vecs = np.asarray(self._encode([texts[i] for i in batch], "document", batch=len(batch)))
            for i, v in zip(batch, vecs):
                out[i] = v
            since_clear += len(batch)
            if since_clear >= self.clear_every:
                self.clear_cache()
                since_clear = 0
        if since_clear:
            self.clear_cache()
        return _normalise(np.stack(out), self.dims)

    def documents(self, texts: list[str]) -> np.ndarray:
        if not texts:
            return np.zeros((0, self.dims), dtype=np.float32)
        texts = list(texts)
        if self.tokens > 0:
            return self._budgeted(texts)
        if self.device not in ("mps", "cuda"):
            return _normalise(self._encode(texts, "document"), self.dims)
        parts = []
        for i in range(0, len(texts), self.clear_every):
            parts.append(np.asarray(self._encode(texts[i:i + self.clear_every], "document")))
            self.clear_cache()
        return _normalise(np.concatenate(parts), self.dims)

    def clear_cache(self) -> None:
        """Give the GPU's cached memory back (mps or cuda; nothing on cpu). Never raises."""
        if self.device not in ("mps", "cuda"):
            return
        try:
            import torch
            getattr(torch, self.device).empty_cache()
        except Exception:
            pass

    def query(self, text: str) -> np.ndarray:
        return _normalise(self._encode([text], "query"), self.dims)[0]
