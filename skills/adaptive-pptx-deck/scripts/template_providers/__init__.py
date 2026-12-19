"""可插拔原生可编辑模板源注册包（7 大在线源 + 本地库，禁止整页位图源）。"""
from __future__ import annotations

from .base import (
    MIN_EDITABLE_SLIDE_RATIO,
    MIN_TEMPLATE_SLIDES,
    NonEditableTemplateError,
    PROVIDER_REGISTRY,
    TemplateCandidate,
    TemplateProvider,
    assert_editable_pptx,
    default_template_home,
    quick_check_editable_pptx,
    register_provider,
)
from . import allppt  # noqa: F401
from . import googleslidesthemes  # noqa: F401
from . import local  # noqa: F401
from . import presentationgo  # noqa: F401
from . import showeet  # noqa: F401
from . import slidescarnival  # noqa: F401
from . import slidesmania  # noqa: F401
from . import thepopp  # noqa: F401

__all__ = [
    "MIN_EDITABLE_SLIDE_RATIO",
    "MIN_TEMPLATE_SLIDES",
    "NonEditableTemplateError",
    "PROVIDER_REGISTRY",
    "TemplateCandidate",
    "TemplateProvider",
    "assert_editable_pptx",
    "default_template_home",
    "quick_check_editable_pptx",
    "register_provider",
    "get_providers",
]

DEFAULT_PROVIDER_ORDER: tuple[str, ...] = (
    "slidescarnival",
    "presentationgo",
    "thepopp",
    "googleslidesthemes",
    "slidesmania",
    "allppt",
    "showeet",
    "local",
)


def get_providers(source: str = "all") -> list[TemplateProvider]:
    """按逗号分隔的源名或 ``all`` 实例化 Provider 列表。"""
    key = (source or "all").strip().lower()
    if key == "all":
        names = [n for n in DEFAULT_PROVIDER_ORDER if n in PROVIDER_REGISTRY]
        for n in PROVIDER_REGISTRY:
            if n not in names:
                names.append(n)
    else:
        names = [p.strip() for p in key.split(",") if p.strip()]
    out: list[TemplateProvider] = []
    for name in names:
        cls = PROVIDER_REGISTRY.get(name)
        if cls is None:
            avail = ", ".join(sorted(PROVIDER_REGISTRY))
            raise ValueError(f"未知模板源 {name!r}；可用：{avail} 或 all")
        out.append(cls())
    return out
