"""设计评审子包的错误类型：显式失败，不静默降级。"""

from __future__ import annotations


class DesignValidationError(ValueError):
    """模型/JSON 契约校验失败。"""

    def __init__(self, message: str, *, field: str | None = None) -> None:
        self.field = field
        self.message = message
        text = f"{field}: {message}" if field else message
        super().__init__(text)


class ProfileNotFoundError(ValueError):
    """请求的 design profile 不存在（必须显式报错，不得静默回退默认 profile）。"""


class ProfileValidationError(DesignValidationError):
    """profile JSON 结构或语义校验失败。"""


class StylePackNotFoundError(DesignValidationError):
    """请求的内置风格模板包不存在（必须显式报错，不得静默回退默认风格）。"""


class StylePackValidationError(DesignValidationError):
    """风格模板包 JSON 结构、token 或语义校验失败。"""


class DesignInputError(ValueError):
    """输入（PPTX/渲染图/评审契约/评审器返回值）缺失或非法。"""

    def __init__(self, message: str, *, code: str = "design_input_error") -> None:
        self.code = code
        self.message = message
        super().__init__(f"{code}: {message}")


class CriticError(RuntimeError):
    """可插拔评审器显式失败；code 稳定，便于 Composite 记录与测试断言。"""

    def __init__(self, code: str, message: str) -> None:
        self.code = code
        self.message = message
        super().__init__(f"{code}: {message}")


class ReplayError(CriticError):
    """离线 Replay 响应非法、缺字段、超时、截断或包含未知 finding。"""
