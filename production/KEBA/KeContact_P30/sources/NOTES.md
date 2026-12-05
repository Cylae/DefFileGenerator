# Provenance & Wiring Notes — KEBA KeContact P30 (c-series / x-series EVSE)

- **Official Reference**: *KEBA KeContact P30 Modbus TCP Programmer's Guide* (`https://www.keba.com`).
- **Network Interface**: Ethernet `RJ45` on WebdynSunPM `LAN1` OT VLAN, **Modbus TCP Port `502`**, **Unit ID `255`**.
- **Hardware Commissioning Prerequisite**: Set internal DIP switch **`DSW1.3 = ON`** and reboot via service button `T1` to enable Modbus TCP (mutually exclusive with legacy UDP mode).
- **Polling Rule**: Keep polling interval `> 0.5 s` to avoid overloading the wallbox MCU. Writable control registers `5004..5020` use `FC 06` (`U16`).
