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
- The pinned public deployment package `Agentic-Harness-Stack/change-harness-dist` remains required by the reusable workflow pins; it is a public distribution package and should not be removed without a root-approved migration.

## Residual warnings to monitor

- `onboard_app_id` / `onboard_app_private_key` remain unset; the harness checkout falls back to `github.token` while the pinned distribution repository is public. Configure App credentials if that repository becomes private.
- The enforce run reports a non-blocking warning that the root-establishment head-tree checkout is unavailable; R2 admission passed, but C0/root-approval paths should be re-verified separately when changed.
