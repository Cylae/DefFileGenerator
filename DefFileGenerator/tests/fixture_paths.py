"""Directories for immutable test inputs and manual battery outputs."""

from pathlib import Path

FIXTURES = Path(__file__).resolve().parent / "fixtures"
STRESS_FIXTURES = FIXTURES / "stress"
TORTURE_FIXTURES = FIXTURES / "torture"
BATTERY_OUTPUTS = FIXTURES.parents[2] / "build" / "test-batteries"
