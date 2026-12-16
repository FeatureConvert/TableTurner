# Repository consolidation, 16 December 2026

The canonical branch is `main`. Original branch tips are preserved as GitHub tags below. No force-push was used. Tags retain historical code and experiments without keeping extra live branches.

Retained current v1.1 converter behavior and reconciled prepared instructions/ignore rules. v2.0-wip (broader feature keys, splicing, mat_peptide, RNA editing and multi-segment support) remains preserved in archive tags because it is explicitly held pending scientific review. It is not enabled by this housekeeping task; published example output is unchanged.

Recover an archived branch with `git fetch origin --tags`, then `git switch -c recovered-work <tag>`. Review old code before integrating it.

| Original ref | Archive tag | Commit |
|---|---|---|
| `refs/heads/gpt-prep` | `archive/cleanup-20261216/local/gpt-prep` | `78bc366459cd5eed199639d66b9158a9f4e5544c` |
| `refs/remotes/origin/gpt-prep` | `archive/cleanup-20261216/remote/gpt-prep` | `78bc366459cd5eed199639d66b9158a9f4e5544c` |
| `refs/remotes/origin/v2.0-wip` | `archive/cleanup-20261216/remote/v2.0-wip` | `c1c3f020b7944dd8277dc9df748914f8a1b726bc` |
