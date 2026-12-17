from __future__ import annotations

import importlib.util
import subprocess
import sys
import textwrap
import types

import numpy as np
import pytest

from crecsearch import embed
from crecsearch.embed import Embedder, quantize
from crecsearch.testing.fakes import FakeEmbedder


def test_quantize_round_trip_cosine_close():
    rng = np.random.default_rng(0)
    v = rng.standard_normal((50, 256)).astype(np.float32)
    v /= np.linalg.norm(v, axis=1, keepdims=True)
    q = quantize(v)
    assert q.dtype == np.int8 and q.shape == v.shape
    back = q.astype(np.float32) / 127
    cos = (v * back).sum(1) / (np.linalg.norm(v, axis=1) * np.linalg.norm(back, axis=1))
    assert cos.min() > 0.99


def test_quantize_rounds_and_clips():
    q = quantize(np.array([[0.5, -0.5, 1.2, -3.0, 0.004, 1.0]], dtype=np.float32))
    assert q.tolist() == [[64, -64, 127, -127, 1, 127]]


def test_embedder_import_is_lazy(tmp_path):
    # A stand-in sentence_transformers/torch that records being imported.
    for mod in ("sentence_transformers", "torch"):
        (tmp_path / f"{mod}.py").write_text(f"import builtins\nbuiltins._imported_{mod} = True\n")
    code = textwrap.dedent(f"""
        import builtins, sys
        sys.path.insert(0, {str(tmp_path)!r})
        import crecsearch.indexer, crecsearch.embed, crecsearch.progress
        print(hasattr(builtins, "_imported_sentence_transformers"), hasattr(builtins, "_imported_torch"),
              "torch" in sys.modules, "sentence_transformers" in sys.modules)
    """)
    out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=True,
                         cwd=str(__import__("pathlib").Path(__file__).resolve().parents[2]))
    assert out.stdout.split() == ["False", "False", "False", "False"]


class _Model:
    """A stand-in SentenceTransformer recording how it is called."""

    instances: list["_Model"] = []

    def __init__(self, model_id, device=None, truncate_dim=None, **kwargs):
        self.args = (model_id, device, truncate_dim)
        self.kwargs = kwargs
        self.calls: list[tuple] = []
        _Model.instances.append(self)

    def _vecs(self, texts):
        rng = np.random.default_rng(len(texts))
        return rng.standard_normal((len(texts), self.args[2])) * 3  # not normalised

    def encode_query(self, texts, **kw):
        self.calls.append(("encode_query", list(texts) if isinstance(texts, list) else texts, kw))
        return self._vecs(texts if isinstance(texts, list) else [texts])

    def encode_document(self, texts, **kw):
        self.calls.append(("encode_document", list(texts), kw))
        return self._vecs(texts)


class _OldModel(_Model):
    encode_query = None
    encode_document = None

    def encode(self, texts, prompt_name=None, **kw):
        self.calls.append(("encode", list(texts), prompt_name))
        return self._vecs(texts)


def _fake_st(monkeypatch, cls):
    mod = types.ModuleType("sentence_transformers")
    mod.SentenceTransformer = cls
    monkeypatch.setitem(sys.modules, "sentence_transformers", mod)
    # the host's own device (mps on a Mac, cuda) would load "auto" in float16: tests that
    # need a device set it themselves
    monkeypatch.setattr(embed, "_default_device", lambda: "cpu")
    _Model.instances.clear()


def test_embedder_uses_document_and_query_prompts_and_normalises(monkeypatch):
    _fake_st(monkeypatch, _Model)
    e = Embedder("some/model", 8, device="cpu")
    m = _Model.instances[0]
    assert m.args == ("some/model", "cpu", 8)
    d = e.documents(["one", "two", "three"])
    assert d.dtype == np.float32 and d.shape == (3, 8)
    assert np.allclose(np.linalg.norm(d, axis=1), 1.0, atol=1e-5)
    q = e.query("a question")
    assert q.dtype == np.float32 and q.shape == (8,)
    assert np.isclose(np.linalg.norm(q), 1.0, atol=1e-5)
    assert [c[0] for c in m.calls] == ["encode_document", "encode_query"]
    assert e.documents([]).shape == (0, 8)


def test_embedder_falls_back_to_prompt_names(monkeypatch):
    _fake_st(monkeypatch, _OldModel)
    e = Embedder("old/model", 8)
    e.documents(["x"])
    e.query("y")
    m = _Model.instances[0]
    assert [(c[0], c[2]) for c in m.calls] == [("encode", "document"), ("encode", "query")]


def test_embeddinggemma_2_loads_text_only_with_its_retrieval_prompts(monkeypatch):
    # I4: the text encoder alone (no vision or audio towers), the model card's query and
    # document prompts, and no revision unless one is set
    _fake_st(monkeypatch, _Model)
    e = Embedder("google/embeddinggemma-2", 8)
    m = _Model.instances[0]
    assert m.args == ("google/embeddinggemma-2", None, 8)
    assert m.kwargs == {"config_kwargs": {"vision_config": None, "audio_config": None}}
    e.documents(["x"])
    e.query("y")
    assert [(c[0], c[2]) for c in m.calls] == [
        ("encode_document", {"prompt_name": "Document", "convert_to_numpy": True, "batch_size": 8}),
        ("encode_query", {"prompt_name": "SearchQuery", "convert_to_numpy": True})]
    Embedder("google/embeddinggemma-2", 8, revision="0123abc")
    assert _Model.instances[1].kwargs["revision"] == "0123abc"
    _fake_st(monkeypatch, _OldModel)
    e = Embedder("google/embeddinggemma-2", 8)
    e.documents(["x"])
    e.query("y")
    assert [(c[0], c[2]) for c in _Model.instances[0].calls] == [
        ("encode", "Document"), ("encode", "SearchQuery")]


def test_other_models_keep_their_own_default_prompts(monkeypatch):
    _fake_st(monkeypatch, _Model)
    e = Embedder("some/model", 8)
    assert _Model.instances[0].kwargs == {}
    e.documents(["x"])
    assert _Model.instances[0].calls[0][2] == {"convert_to_numpy": True, "batch_size": 8}


def test_embed_batch_is_the_encode_batch_size_for_documents_only(monkeypatch):
    _fake_st(monkeypatch, _Model)
    e = Embedder("m", 8, batch=32)
    e.documents(["x"])
    e.query("y")
    calls = _Model.instances[0].calls
    assert calls[0][2]["batch_size"] == 32 and "batch_size" not in calls[1][2]


@pytest.mark.parametrize("dtype,device,expected", [
    ("auto", "mps", "float16"), ("auto", "cuda", "float16"), ("auto", "cuda:1", "float16"),
    ("auto", "cpu", None), ("float32", "mps", None), ("float16", "cpu", "float16"),
    ("float16", "mps", "float16")])
def test_embed_dtype_resolves_per_device(monkeypatch, dtype, device, expected):
    _fake_st(monkeypatch, _Model)
    Embedder("m", 8, device=device, dtype=dtype)
    kw = _Model.instances[0].kwargs
    assert kw.get("model_kwargs", {}).get("torch_dtype") == expected


def test_embed_dtype_auto_detects_the_default_device(monkeypatch):
    _fake_st(monkeypatch, _Model)
    monkeypatch.setattr(embed, "_default_device", lambda: "mps")
    Embedder("m", 8)
    assert _Model.instances[0].kwargs["model_kwargs"] == {"torch_dtype": "float16"}
    monkeypatch.setattr(embed, "_default_device", lambda: "cpu")
    Embedder("m", 8)
    assert "model_kwargs" not in _Model.instances[1].kwargs


def test_embed_dtype_keeps_the_models_own_model_kwargs(monkeypatch):
    _fake_st(monkeypatch, _Model)
    monkeypatch.setitem(embed._MODELS, "own/model", ({"model_kwargs": {"x": 1}}, {}))
    Embedder("own/model", 8, device="mps", dtype="auto")
    assert _Model.instances[0].kwargs["model_kwargs"] == {"x": 1, "torch_dtype": "float16"}


def test_cli_embedder_passes_the_embed_settings(monkeypatch):
    from crecsearch import cli
    from crecsearch.config import Config
    import sqlite3
    _fake_st(monkeypatch, _Model)
    cfg = Config(sqlite3.connect(":memory:"))
    cfg.set("embed_dtype", "float16")
    cfg.set("embed_batch", "16")
    e = cli._make_embedder(cfg)
    assert _Model.instances[0].kwargs["model_kwargs"] == {"torch_dtype": "float16"}
    e.documents(["x"])
    assert _Model.instances[0].calls[0][2]["batch_size"] == 16


def test_cli_embedder_passes_the_index_model_revision(monkeypatch):
    from crecsearch import cli
    from crecsearch.config import Config
    import sqlite3
    _fake_st(monkeypatch, _Model)
    cfg = Config(sqlite3.connect(":memory:"))
    cli._make_embedder(cfg)
    assert "revision" not in _Model.instances[0].kwargs  # empty: the latest
    cfg.set("model_revision", "0123abc")
    cli._make_embedder(cfg)
    assert _Model.instances[1].kwargs["revision"] == "0123abc"


def test_offline_cache_check_uses_the_revision(monkeypatch):
    _fake_st(monkeypatch, _Model)
    hub = types.ModuleType("huggingface_hub")
    seen = []
    hub.try_to_load_from_cache = lambda repo_id, filename, revision=None: seen.append(revision) or "/x"
    monkeypatch.setitem(sys.modules, "huggingface_hub", hub)
    monkeypatch.setenv("HF_HUB_OFFLINE", "1")
    Embedder("org/here", 8, revision="0123abc")
    assert seen and set(seen) == {"0123abc"}


def test_embedder_truncates_wider_output(monkeypatch):
    class Wide(_Model):
        def _vecs(self, texts):
            return np.ones((len(texts), 16))
    _fake_st(monkeypatch, Wide)
    v = Embedder("m", 8).documents(["x"])
    assert v.shape == (1, 8) and np.isclose(np.linalg.norm(v[0]), 1.0)


def test_fake_embedder_similar_texts_are_near():
    e = FakeEmbedder(64)
    a, b, c = e.documents(["silver coinage and the gold standard",
                           "the gold standard and silver coinage debate",
                           "lighthouse on the harbor river bridge"])
    assert e.documents(["silver coinage"]).dtype == np.float32
    assert np.isclose(np.linalg.norm(a), 1.0)
    assert a @ b > 0.8 and a @ b > a @ c + 0.3
    assert np.array_equal(FakeEmbedder(64).query("x y"), FakeEmbedder(64).query("x y"))


@pytest.mark.skipif(importlib.util.find_spec("sentence_transformers") is None,
                    reason="sentence_transformers not installed (runs on the Mac)")
def test_real_model_query_nearer_its_document():  # pragma: no cover - needs the model
    from crecsearch.config import DEFAULTS
    e = Embedder(DEFAULTS["model"], int(DEFAULTS["dims"]))
    docs = e.documents(["The Senate debated the tariff on imported wool.",
                        "A bill to build a lighthouse at the mouth of the river."])
    q = e.query("wool tariff")
    assert docs.shape == (2, int(DEFAULTS["dims"]))
    assert q @ docs[0] > q @ docs[1]


def test_embed_module_exposes_no_model_at_import():
    assert not hasattr(embed, "SentenceTransformer")


# --- a model that isn't installed (Task 11 fix round) --------------------------------------

def _fake_hub(monkeypatch, cached: dict[str, str]):
    hub = types.ModuleType("huggingface_hub")
    hub.try_to_load_from_cache = lambda repo_id, filename, revision=None: cached.get(f"{repo_id}/{filename}")
    monkeypatch.setitem(sys.modules, "huggingface_hub", hub)


def test_missing_model_offline_is_model_not_installed(monkeypatch):
    _fake_st(monkeypatch, _Model)
    _fake_hub(monkeypatch, {})
    monkeypatch.setenv("HF_HUB_OFFLINE", "1")
    with pytest.raises(embed.ModelNotInstalled) as info:
        Embedder("org/absent", 8)
    assert "Search model not installed" in str(info.value) and "org/absent" in str(info.value)
    assert isinstance(info.value, RuntimeError)
    assert _Model.instances == []  # it didn't try (and fail obscurely) to load it


def test_cached_model_offline_loads(monkeypatch):
    _fake_st(monkeypatch, _Model)
    _fake_hub(monkeypatch, {"org/here/modules.json": "/srv/models/hub/x/modules.json"})
    monkeypatch.setenv("HF_HUB_OFFLINE", "1")
    Embedder("org/here", 8)
    assert len(_Model.instances) == 1


def test_online_does_not_check_the_cache(monkeypatch):
    _fake_st(monkeypatch, _Model)
    _fake_hub(monkeypatch, {})
    monkeypatch.delenv("HF_HUB_OFFLINE", raising=False)
    Embedder("org/any", 8)
    assert len(_Model.instances) == 1


def test_missing_model_library_is_model_not_installed(monkeypatch):
    monkeypatch.setitem(sys.modules, "sentence_transformers", None)  # import fails
    with pytest.raises(embed.ModelNotInstalled, match="Search model not installed"):
        Embedder("org/any", 8)


class _TextModel(_Model):
    """Each text's vector depends only on the text, so chunking can't change the output."""

    def _vecs(self, texts):
        return np.array([[(ord(t[0]) + i) % 7 + 1 for i in range(self.args[2])] for t in texts],
                        dtype=np.float32)


def _fake_torch(monkeypatch):
    cleared = []
    torch = types.ModuleType("torch")
    torch.mps = types.SimpleNamespace(empty_cache=lambda: cleared.append("mps"))
    torch.cuda = types.SimpleNamespace(empty_cache=lambda: cleared.append("cuda"))
    monkeypatch.setitem(sys.modules, "torch", torch)
    return cleared


def _doc_sizes():
    return [len(c[1]) for c in _Model.instances[0].calls if c[0] == "encode_document"]


def test_documents_on_mps_encode_in_groups_and_clear_the_cache_after_each(monkeypatch):
    _fake_st(monkeypatch, _TextModel)
    cleared = _fake_torch(monkeypatch)
    texts = [chr(ord("a") + i) * 3 for i in range(7)]
    grouped = Embedder("m", 8, device="mps", clear_every=3).documents(texts)
    assert _doc_sizes() == [3, 3, 1] and cleared == ["mps"] * 3
    whole = Embedder("m", 8, device="cpu", clear_every=3).documents(texts)
    assert np.array_equal(grouped, whole)  # same vectors in the same order


def test_documents_on_cuda_clear_the_cuda_cache(monkeypatch):
    _fake_st(monkeypatch, _TextModel)
    cleared = _fake_torch(monkeypatch)
    Embedder("m", 8, device="cuda:0", clear_every=2).documents(["a", "b", "c"])
    assert _doc_sizes() == [2, 1] and cleared == ["cuda"] * 2


def test_documents_on_cpu_are_one_call_and_touch_no_cache(monkeypatch):
    _fake_st(monkeypatch, _TextModel)
    cleared = _fake_torch(monkeypatch)
    Embedder("m", 8, device="cpu", clear_every=2).documents(["a", "b", "c"])
    assert _doc_sizes() == [3] and cleared == []


def test_device_none_uses_the_default_device_for_cache_clearing(monkeypatch):
    _fake_st(monkeypatch, _TextModel)
    cleared = _fake_torch(monkeypatch)
    monkeypatch.setattr(embed, "_default_device", lambda: "mps")
    Embedder("m", 8, clear_every=5).documents(["a"] * 6)
    assert _doc_sizes() == [5, 1] and cleared == ["mps"] * 2


def test_clearing_the_cache_never_fails_the_embedding(monkeypatch):
    _fake_st(monkeypatch, _TextModel)
    torch = types.ModuleType("torch")  # no mps/cuda attributes at all
    monkeypatch.setitem(sys.modules, "torch", torch)
    e = Embedder("m", 8, device="mps", clear_every=1)
    assert e.documents(["a", "b"]).shape == (2, 8)
    e.clear_cache()


def test_cli_embedder_passes_embed_clear_every(monkeypatch):
    from crecsearch import cli
    from crecsearch.config import Config
    import sqlite3
    _fake_st(monkeypatch, _TextModel)
    _fake_torch(monkeypatch)
    cfg = Config(sqlite3.connect(":memory:"))
    assert cfg.int("embed_clear_every") == 100
    cfg.set("embed_clear_every", "2")
    e = cli._make_embedder(cfg)
    e.device = "mps"
    e.documents(["a", "b", "c"])
    assert _doc_sizes() == [2, 1]


# ---- batches by a token budget (embed_tokens) ----------------------------------------------------
def test_token_batches_put_long_texts_in_small_batches():
    lengths = [500, 2000, 480, 510, 1900, 30, 520, 490]
    batches = embed.token_batches(lengths, budget=2000, cap=3)
    assert sorted(i for b in batches for i in b) == list(range(len(lengths)))  # each once
    for b in batches:
        assert len(b) <= 3 and max(lengths[i] for i in b) * len(b) <= 2000 or len(b) == 1
    assert [1] in batches and [4] in batches  # the outliers alone
    # a text longer than the whole budget still gets a batch of its own
    assert embed.token_batches([5000, 10], budget=1000, cap=8) == [[0], [1]]


class _TokModel(_TextModel):
    class tokenizer:  # (a fake tokenizer: one token per character)
        def __call__(self, texts, **kw):
            return {"input_ids": [list(t) for t in texts]}
    tokenizer = tokenizer()


def test_documents_with_a_token_budget_keep_the_order_and_the_vectors(monkeypatch):
    _fake_st(monkeypatch, _TokModel)
    _fake_torch(monkeypatch)
    texts = ["a" * 10, "b" * 200, "c" * 12, "d" * 11, "e" * 190, "f" * 9]
    plain = Embedder("m", 8, device="cpu").documents(texts)
    _Model.instances.clear()
    budgeted = Embedder("m", 8, device="cuda", batch=4, tokens=220, clear_every=1000).documents(texts)
    assert np.array_equal(budgeted, plain)  # same vectors, same order
    sizes = sorted(_doc_sizes())
    assert sizes == [1, 1, 4]  # the two long ones alone, the four short together
    for c in _Model.instances[0].calls:
        if c[0] == "encode_document":
            assert c[2]["batch_size"] == len(c[1])


def test_cli_embedder_passes_embed_tokens(monkeypatch):
    from crecsearch import cli
    from crecsearch.config import Config
    import sqlite3
    _fake_st(monkeypatch, _TextModel)
    _fake_torch(monkeypatch)
    cfg = Config(sqlite3.connect(":memory:"))
    assert cfg.int("embed_tokens") == 0  # off: fixed batches of embed_batch, as before
    cfg.set("embed_tokens", "16384")
    assert cli._make_embedder(cfg).tokens == 16384
