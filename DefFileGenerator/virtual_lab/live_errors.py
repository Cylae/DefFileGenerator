"""Live prober error types."""

from __future__ import annotations


class ReadOnlySafetyError(RuntimeError):
    """Raised when a write operation or mismatched target violates read-only safety."""

    def __init__(
        self,
        message: str = "Write operation blocked: live prober is in read-only mode.",
        *,
        code: str = "E_LIVE_READ_ONLY_VIOLATION",
    ) -> None:
        super().__init__(message)
        self.code = code


class OptionalDependencyError(RuntimeError):
    """Raised when an optional runtime dependency (such as pyserial for RTU) is missing."""

    def __init__(
        self,
        message: str,
        *,
        code: str = "E_RTU_DEPENDENCY_MISSING",
    ) -> None:
        super().__init__(message)
        self.code = code


class ModbusProtocolError(RuntimeError):
    """Raised when a Modbus target returns an exception frame or invalid protocol response."""

    def __init__(
        self,
        message: str,
        *,
        fc: int,
        address: int,
        exception_code: int | None = None,
    ) -> None:
        super().__init__(message)
        self.fc = fc
        self.address = address
        self.exception_code = exception_code
