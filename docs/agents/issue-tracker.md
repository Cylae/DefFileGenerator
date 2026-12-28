# Local Markdown issues

Publishing a spec or ticket means writing a local file under `.scratch/` in this checkout. Git ignores this directory. Create the feature directory when needed.

- Save the spec at `.scratch/<feature-slug>/spec.md`.
- Write one ticket per file at `.scratch/<feature-slug>/issues/<NN>-<slug>.md`. Number tickets from `01` in dependency order, with blockers first.
- Put `Status:` and `Blocked by:` near the top. List blocker numbers or `None`. A ticket is unblocked when every listed ticket is resolved.
- Fetch a ticket by path or by number within its feature. If the number is ambiguous, ask which feature it belongs to.
- Append discussion under `## Comments` to preserve the history.

## Wayfinding operations

For `/wayfinder`, use `.scratch/<effort>/map.md` and the same numbered `issues/` layout. Record the question and a `Type:` of `research`, `prototype`, `grilling` or `task` in each ticket.

Pick the lowest-numbered open, unclaimed ticket with no unresolved blockers. Save `Status: claimed` before starting. Append the result under `## Answer`, set `Status: resolved`, then add a summary and a link to the ticket under `## Decisions so far` in `map.md`.
