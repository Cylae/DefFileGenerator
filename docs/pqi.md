# PQI trial definitions

[Data points for PQI-DA smart](https://www.a-eberle.de/wp-content/uploads/2021/02/IL_PQI-DA-smart_Modbus_EN.pdf) and [PQI-DE](https://www.a-eberle.de/wp-content/uploads/2021/02/IL_PQI-DE_Modbus_DE.pdf) list the same 20 floating-point measurements on physical page 3 at addresses 102 through 140 in steps of two. The trial profiles exclude the time field and angle. The addresses are used as printed. Confirm frequency at 102 before relying on this interpretation.

Both operating manuals specify holding registers for 10 ms measurements and configurable word order in section 13.1.3.2. Use LowWordFirst for factory defaults. HighWordFirst is an alternative only for devices explicitly configured that way. Check firmware and configuration before polling.

- [PQI-DA smart operating manual](https://www.a-eberle.de/wp-content/uploads/2023/05/BA-PQI-DA-smart_EN.pdf)
- [PQI-DE operating manual](https://www.a-eberle.de/wp-content/uploads/2022/07/BA_PQI-DE-144_EN.pdf)

All four originals are archived under [sources/AEberle](../sources/AEberle/).
