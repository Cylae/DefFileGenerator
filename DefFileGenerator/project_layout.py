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

    def production_definition(
        self, manufacturer: str, range_name: str, filename: str
    ) -> Path:
        """Resolve one definition without callers rebuilding catalog paths."""
        return self.production_range(manufacturer, range_name) / filename

    @property
    def sources(self) -> Path:
        return self.root / "sources"

    @property
    def foxess_bundle(self) -> Path:
        return self.root / "FoxESS_P3_H3_Pro_Definitions"

    @property
    def dyness_bundle(self) -> Path:
        return self.root / "Dyness_DH_Series_Definitions"

    @property
    def mars_bundle(self) -> Path:
        return self.root / "MarsRenewable_Definitions"

    @property
    def x7_bundle(self) -> Path:
        return self.root / "X7_Definitions"

    @property
    def catalog_roots(self) -> tuple[Path, ...]:
        """Return primary, alternate, staging and equipment bundle roots."""
        return (
            self.production,
            self.definitions,
            self.generated,
            self.tagged,
            self.foxess_bundle,
            self.dyness_bundle,
            self.mars_bundle,
            self.x7_bundle,
        )

    @property
    def mars_workbook(self) -> Path:
        return (
            self.sources
            / "manuals"
            / "MarsEnergy"
            / "MarsLocalController_IO List_ModbusTCP_V7.0.xlsx"
        )

    @property
    def dyness_protocol(self) -> Path:
        return self.sources / "manuals" / "Dyness" / "Dyness_DH_Series_Modbus_Protocol_V2.2.csv"

    @property
    def foxess_protocol(self) -> Path:
        return (
            self.sources
            / "manuals"
            / "FoxESS"
            / "FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf"
        )


PROJECT_LAYOUT = ProjectLayout(Path(__file__).resolve().parents[1])
