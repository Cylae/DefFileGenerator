"""Deterministic local virtual devices used by integration tests."""

from importlib import import_module

__all__ = [
    "DEFAULT_F32_ADDRESS",
    "DEFAULT_F32_VALUE",
    "DEFAULT_PORT",
    "DEFAULT_REGISTERS",
    "DEFAULT_U16_ADDRESS",
    "DEFAULT_U16_VALUE",
    "DEFAULT_U64_ADDRESS",
    "DEFAULT_U64_VALUE",
    "DEFAULT_UNIT_ID",
    "MAX_READ_REGISTERS",
    "RegisterBank",
    "VirtualModbusTCPServer",
    "read_holding_registers",
    "running_server",
]


def __getattr__(name: str) -> object:
    """Load simulator exports lazily so ``python -m`` stays warning-free."""

    if name not in __all__:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    module = import_module(".modbus_sim", __name__)
    return getattr(module, name)
