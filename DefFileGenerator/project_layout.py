"""Repository paths shared by catalog consumers and maintenance commands."""

from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class ProjectLayout:
    """Resolve repository files relative to the owning checkout."""

    root: Path

    @property
    def production(self) -> Path:
        return self.root / "production"

    @property
    def definitions(self) -> Path:
        return self.root / "Definitions"

    @property
    def generated(self) -> Path:
        return self.root / "generated_definitions"

    @property
    def tagged(self) -> Path:
        return self.root / "tagged_definitions"

    def production_range(self, manufacturer: str, range_name: str) -> Path:
        """Return the canonical WebdynSunPM directory for one production range."""
        return self.production / manufacturer / range_name / "WebdynSunPM"

    def production_definition(self, manufacturer: str, range_name: str, filename: str) -> Path:
        """Resolve one definition without callers rebuilding catalog paths."""
        return self.production_range(manufacturer, range_name) / filename

    @property
    def sources(self) -> Path:
        return self.root / "sources"

    @property
    def examples(self) -> Path:
        return self.root / "examples"

    @property
    def catalog_roots(self) -> tuple[Path, ...]:
        """Return canonical production catalog root."""
        return (self.production,)

    @property
    def mars_workbook(self) -> Path:
        return self.sources / "MarsRenewable" / "MarsLocalController_IO List_ModbusTCP_V7.0.xlsx"

    @property
    def dyness_protocol(self) -> Path:
        return self.sources / "Dyness" / "Dyness_DH_Series_Modbus_Protocol_V2.2.csv"

    @property
    def foxess_protocol(self) -> Path:
        return self.sources / "FoxESS" / "FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf"

    @property
    def x7_workbook(self) -> Path:
        return self.sources / "X7" / "X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx"


PROJECT_LAYOUT = ProjectLayout(Path(__file__).resolve().parents[1])
