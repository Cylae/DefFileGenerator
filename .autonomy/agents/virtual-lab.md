# Virtual Lab Agent

- **Scope:** Loopback Virtual Modbus TCP Equipment Simulator (`DefFileGenerator/virtual_lab/modbus_sim.py`) and closed-loop CSV/INI poller tests (`tests/virtual_lab/test_closed_loop.py`).
- **Inputs:** Equipment register profiles (Inverter, Meter, BESS), generated `.csv`/`.ini` definitions, `GeneratorConfig`.
- **Expected Result:** End-to-end Modbus TCP FC03/FC04 queries decode exact physical values matching the simulator register banks.
- **Stop Conditions:** Bind strictly to `127.0.0.1` ephemeral ports; always close sockets and server threads on exit.
