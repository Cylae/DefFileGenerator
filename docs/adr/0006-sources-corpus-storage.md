# ADR-0006: Storage of the `sources/` Document Corpus Outside Main Git History

- **Status:** Proposed (2026-12-30)
- **Date:** 2026-12-30
- **Supersedes / Extends:** [ADR-0004: V2 Modular Clean Architecture](0004-v2-modular-clean-architecture.md)
- **Scope:** Documentation only. This ADR does not move, rewrite, or delete any file under `sources/` or in Git history.

---

## Context

`sources/` is the canonical, SHA-256-sealed archive of manufacturer manuals and protocol tables used to generate and audit Webdyn definitions ([`sources/README.md`](../../sources/README.md), [`sources/MANIFEST.json`](../../sources/MANIFEST.json)). Catalog integrity, provenance, and several CI jobs currently assume a full checkout of that tree.

Measured on the working tree at `cursor/lean-ci-budget-248d` (`3f0f56cf`, 2026-12-30):

| Measure | Value |
|---|---|
| Files under `sources/` | 761 |
| Bytes under `sources/` | 800,422,838 (~763 MiB / ~800 MB) |
| PDF files | 343 (~727 MiB) |
| Manufacturer directories | 129 |
| Largest single PDF | `sources/ABB/M4M 20_User_Manual.pdf` (16,219,544 bytes) |
| Git pack size | 1.02 GiB (`git count-objects -vH`) |
| Historical `sources/` blobs still reachable | ~781 MiB across 1,086 blobs |

An earlier audit cited ~854 MB in the tree and ~1 GB+ in history. The live measurements above are the figures this decision uses. Sparse/partial clone already exists ([`docs/development.md`](../development.md#lightweight-checkout)), but catalog maintenance, the full test suite, and repository hygiene still require the complete inventory.

The owner intends to make the repository **private**. On GitHub Free for a personal account that change also tightens adjacent quotas: GitHub Actions minutes become budgeted (see the lean-CI stack), and Git LFS is metered. Current GitHub LFS included usage on Free/Pro is **10 GiB storage and 10 GiB bandwidth per month** ([Git LFS billing](https://docs.github.com/en/billing/concepts/product-billing/git-lfs)). Every LFS download, including GitHub Actions, counts against the repository owner's bandwidth. A single full fetch of today's PDF corpus is ~0.73 GiB; a handful of CI jobs per day would exhaust the monthly LFS bandwidth allowance.

Constraints that any storage change must preserve:

1. SHA-256 identity in `MANIFEST.json` remains the integrity source of truth.
2. `sources/` stays the logical path used by extractors, catalog tools, and docs, or a documented fetch step materializes that path before those tools run.
3. `\\WDN-FILES.WEBDYN.COM` remains a **read-only** reference library, never the writeable archive.
4. Private-repo access control must cover whoever can read the manuals (copyrighted vendor documents).
5. This decision record does not itself rewrite history.

---

## Options

### Option A — Keep the corpus in ordinary Git (status quo)

- **Pros:** Zero workflow change; `git clone` yields a complete, offline-capable archive; blame and history stay local.
- **Cons:** Every clone and CI checkout pays ~0.8 GB of current blobs plus ~1 GiB of pack history. History only grows as manuals are replaced. Private clones remain large. Does not meet the goal of storing the corpus *outside* main Git history.

### Option B — Git LFS for `sources/**/*.pdf` (and other large binaries)

- **Pros:** Paths stay `sources/<Manufacturer>/…`. Developers keep a familiar `git lfs pull` workflow. Current corpus (~0.8 GB) fits in the 10 GiB Free storage allowance.
- **Cons:** LFS stores a full copy of every revision, so storage grows with each manual update. Bandwidth is the binding constraint on GitHub Free: CI, forks, and repeated clones consume the 10 GiB/month download quota quickly. Missing `git-lfs` yields pointer files and silent extractor failures unless every workflow installs LFS. History rewrite is still required to shrink `.git`. Private-repo LFS objects inherit repository permissions, which is acceptable, but quota exhaustion blocks pushes.

### Option C — GitHub Release assets

- **Pros:** Removes binaries from Git after a history rewrite; Releases are available on private repositories.
- **Cons:** Hundreds of files do not map cleanly onto release assets. Updating one manufacturer manual means republishing or attaching assets outside the commit that changes `MANIFEST.json`. There is no path-preserving checkout. CI would need a download-and-verify script. Release assets are a poor fit for a living, per-document archive.

### Option D — Separate private data repository

- **Pros:** Main repository history can become small. The data repository keeps ordinary Git semantics (or optional LFS later) without forcing every code clone to fetch manuals. `MANIFEST.json` can stay in the main repository as the integrity ledger; CI catalog jobs clone or sparse-fetch the data repository and verify hashes. Access control is explicit: collaborators who may read vendor PDFs are granted the data repository. Private visibility on both repositories matches the owner's plan. Regular Git clone bandwidth is not billed as LFS bandwidth.
- **Cons:** Two remotes to clone for catalog work. CI and contributor docs must fetch `sources/` before hash verification. A later `git filter-repo` (or equivalent) is required to purge historical blobs from the main repository; that rewrite is a separate, coordinated operation and is out of scope here.

### Option E — External object storage (S3-compatible bucket, or the existing SMB share)

- **Pros:** Cheap bulk storage; lifecycle rules; no GitHub LFS quota.
- **Cons:** New credentials, backup, and availability domain. The Webdyn SMB share is contractually read-only and is not a versioned SSOT. Offline and CI reproducibility depend on network fetch plus hash checks. More operational surface than a second Git repository for a ~1 GB corpus.

---

## Decision

**Recommend Option D: a separate private data repository** for the large `sources/` binaries, with these rules:

1. Keep `sources/MANIFEST.json`, `sources/README.md`, and per-manufacturer `README_DOC.md` files in the main repository. They are small, reviewable, and are the provenance ledger.
2. Store PDF/XLSX/HTML blobs in a dedicated private repository (working name `DefFileGenerator-sources`) using the same `sources/<Manufacturer>/` layout.
3. Materialize `sources/` in developer and CI checkouts with a documented fetch that verifies every blob against `MANIFEST.json` SHA-256 before extraction or catalog gates run.
4. Keep `\\WDN-FILES.WEBDYN.COM` read-only. New manuals are copied *from* the share into the data repository; nothing is written back.
5. After the main repository is private and the data repository is populated and hash-verified, perform a coordinated history rewrite to drop historical `sources/` blobs from the main Git history. Until that rewrite, this ADR remains documentation only.

**Why not Git LFS as the primary store:** the corpus currently fits in 10 GiB of LFS storage, but GitHub Free LFS bandwidth (10 GiB/month) is too small for repeated private CI checkouts of a ~0.73 GiB PDF set. LFS remains a fallback if the owner prefers a single remote and accepts paid LFS bandwidth or a GitHub Team plan.

**Why not Releases or a generic bucket as the primary store:** Releases do not preserve the archive layout; a bucket adds credentials and availability work that a second private Git repository already solves at this size.

Implementation of Option D is a later change. This pull request only records the decision.

---

## Consequences

- Catalog, provenance, and extractor behaviour stay unchanged until a follow-up migration lands. Tests and CI continue to read the in-tree `sources/` corpus.
- Contributor docs (`docs/development.md`, `sources/README.md`) will later describe the two-repository checkout. Lightweight sparse clone remains valid for code-only work.
- Making the main repository private does not by itself shrink clones; the data-repository split plus a later history rewrite does.
- GitHub Free LFS quotas are recorded here so a future LFS proposal can be re-evaluated against measured CI download volume.
- No file under `sources/` is moved or deleted by this ADR.

---

## Décision (FR)

Le corpus `sources/` (mesure du 2026-12-30 : 761 fichiers, ~800 Mo, dont 343 PDF / ~727 Mio ; pack Git ~1,02 Gio) ne doit plus grossir l'historique Git principal. Comme le dépôt doit devenir **privé**, la recommandation est un **dépôt de données privé séparé** pour les binaires, en conservant `MANIFEST.json` et les README de provenance dans le dépôt principal. Git LFS est l'option de repli : le stockage Free (10 Gio) suffit aujourd'hui, mais la bande passante LFS (10 Gio/mois) est trop juste pour les clones CI répétés. Les assets de Release et un bucket externe sont écartés comme stockage principal. Cette ADR est documentaire : aucun fichier n'est déplacé ni supprimé.
