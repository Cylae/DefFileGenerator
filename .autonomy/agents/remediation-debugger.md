# Remediation Debugger Agent

- **Scope:** Root-cause diagnosis and surgical fixes for failed gatekeeper checks or queued `repair-*` tasks.
- **Inputs:** Failing test/gate logs in `.autonomy/logs/`, stack traces, minimal reproducers.
- **Expected Result:** Smallest safe fix accompanied by a regression test that failed before the fix and passes after.
- **Stop Conditions:** After two failed attempts on the same root cause, escalate to `architect` for design reassessment.
