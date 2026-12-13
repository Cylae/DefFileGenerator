"""Closed-loop proof for the local Modbus TCP virtual lab."""

from __future__ import annotations

import csv
import io
import struct
from pathlib import Path

from DefFileGenerator.virtual_lab.modbus_sim import (
    DEFAULT_F32_ADDRESS,
    DEFAULT_F32_VALUE,
    DEFAULT_HOST,
    DEFAULT_U16_ADDRESS,
    DEFAULT_U16_VALUE,
    DEFAULT_U64_ADDRESS,
    DEFAULT_U64_VALUE,
    read_holding_registers,
    running_server,
)


def _write_definition(path: Path) -> None:
    rows = [
        ["Modbus", "VirtualLab", "DefFileGenerator", "Deterministic", "0", "", "", "", "", "", ""],
        [
            "1",
            "3",
            str(DEFAULT_U16_ADDRESS),
            "U16",
            "",
            "Status",
            "STATUS",
            "1.000000",
            "0.000000",
            "",
            "4",
        ],
        [
            "2",
            "3",
            str(DEFAULT_F32_ADDRESS),
            "F32",
            "",
            "Power",
            "P_AC",
            "1.000000",
            "0.000000",
            "W",
            "4",
        ],
        [
            "3",
            "3",
            str(DEFAULT_U64_ADDRESS),
            "U64",
            "",
            "Energy total",
            "E_TOT",
            "1.000000",
            "0.000000",
            "Wh",
            "4",
        ],
    ]
    output = io.StringIO(newline="")
    writer = csv.writer(output, delimiter=";", lineterminator="\r\n")
    writer.writerows(rows)
    path.write_text(output.getvalue(), encoding="utf-8", newline="")


def _read_definition(path: Path) -> list[dict[str, str]]:
    with path.open("r", encoding="utf-8", newline="") as handle:
        rows = list(csv.reader(handle, delimiter=";"))
    assert len(rows) == 4
    assert all(len(row) == 11 for row in rows)
    return [
        {
            "index": row[0],
            "function": row[1],
            "address": row[2],
            "type": row[3],
            "tag": row[6],
        }
        for row in rows[1:]
    ]


def test_closed_loop_definition_csv_to_real_fc03_values(tmp_path: Path) -> None:
    definition = tmp_path / "MET_VirtualLab_Deterministic.csv"
    _write_definition(definition)
    rows = _read_definition(definition)

    decoded: dict[str, int | float] = {}
    with running_server(port=0) as server:
        for row in rows:
            assert row["function"] == "3"
            address = int(row["address"])
            register_count = {"U16": 1, "F32": 2, "U64": 4}[row["type"]]
            words = read_holding_registers(DEFAULT_HOST, server.port, address, register_count)
            if row["type"] == "U16":
                decoded[row["tag"]] = words[0]
            elif row["type"] == "F32":
                decoded[row["tag"]] = struct.unpack(
                    ">f", b"".join(word.to_bytes(2, "big") for word in words)
                )[0]
            else:
                high = (words[0] << 16) | words[1]
                low = (words[2] << 16) | words[3]
                decoded[row["tag"]] = (high << 32) | low

        assert server.requests_served == 3

    assert decoded == {
        "STATUS": DEFAULT_U16_VALUE,
        "P_AC": DEFAULT_F32_VALUE,
        "E_TOT": DEFAULT_U64_VALUE,
    }
