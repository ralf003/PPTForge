# Change Harness Post-Deploy Verification

Date: 2026-12-21 (UTC)

This note records the post-deployment audit of the Change Harness admission path in `ralf003/PPTForge`.

## Verified automatic R2 merge

- PR #69 (`fix: keep repaired text within reviewer limits`) changed `src/pptforge/roles/designer.py` and `tests/test_pipeline_loop.py` (R2).
- Required checks completed successfully: CI `quality (3.11/3.12/3.13)`, `base-ref / base-ref trusted tests`, `change-harness-pr / preflight`, `change-harness-verify / verify`, `reviewer-evidence` `prepare` + `review`, and `change-harness/verdict`.
- Merged at `2026-12-21T01:36:11Z` by `app/pptforge-change-harness-merger` (merge commit `e3e8129`), with no human merge action.
- The head branch was deleted after merge after enabling `deleteBranchOnMerge: true`.

## Repository cleanup

- Closed superseded/stale PRs #6, #7, and #26 with references to the merged replacements.
- Deleted stale remote branches for merged/closed PRs.
- Archived the two pre-existing PR-less branches as tags (`archive/five-roles-workflow-20261120`, `archive/visual-failure-visible-20261120`) and deleted the branches.
- Remote branches now remain limited to `main`, the system `ledger` branch, and active PR branches.

## Governance configuration

- Enabled repository variable `CHANGE_HARNESS_AUTHOR_OVERLAY=true` so the ADR 0009 self-review exclusion overlay is active on subsequent runs.
- Branch deletion after merge is enabled at repository level (`deleteBranchOnMerge: true`).
- The former public deployment package has been retired and removed. Consumer-local workflows fetch the public pinned GHCR tool image `ghcr.io/agentic-harness-stack/change-harness@sha256:6d0e652abfbb727c6030bee42ddb2be575b6b6904caf3200984e187e91515422`; no private harness checkout is used. Repository-level secret forwarding copies were removed after the inline enforce workflow moved privileged jobs back to the `admission` environment.

## Residual warnings to monitor

- The GHCR tool image is pinned by digest in consumer workflows; updating the package requires a root-approved workflow change.
- The unified public package contains the CLI, consumer bundle, role services and optional control plane. The inline enforce workflow pins `--workflow-sha 19063a8f` to match the image distribution manifest source commit. Consumer-local reusable workflows (`change-harness-pr-reusable`, `change-harness-verify-reusable`, `base-ref-reusable`) and the inline enforce workflow must be kept aligned with the audited tool package.
