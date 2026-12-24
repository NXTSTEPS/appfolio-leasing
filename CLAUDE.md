# CLAUDE.md

Read [`AGENTS.md`](AGENTS.md) first: the install rules and AppFolio's 500 report runs a day per login.

<!-- BEGIN shared-agent-rules -->
## Git rules for every agent (Claude, Codex, any other)

The same text is in every repo's `CLAUDE.md` and `AGENTS.md`. Where this repo has its own stricter rule
(who may merge, how to deploy, CI limits), the repo's rule wins.

1. **Start clean.** Run `git status` and `git fetch --prune origin`. The main folder stays on `main` with no
   edits; the only change allowed there is `git pull --ff-only`. If it holds changes you didn't make, leave
   them alone and tell the owner.
2. **Never edit, commit or push on `main`.** One branch per task, named `claude/<topic>` or `codex/<topic>`,
   started from the latest `origin/main`, in its own worktree.
3. **Worktrees go only in your tool's own folder:** Claude `<repo>/.claude/worktrees/<topic>`, Codex
   `~/.codex/worktrees/<topic>`. Never put one beside the project, and never clone or copy the project to get a
   clean or release copy.
4. **Finish before you stop.** Before a session ends or waits on someone, commit, push the branch and open a PR
   (a draft if unfinished, saying what's left). If a push fails, write this on its own line in your last message:
   `NOT PUSHED: <branch> is only on this PC, because <reason>`.
5. **Clean up after the merge.** When the PR is merged or closed, remove its worktree and delete the branch, here
   and on GitHub, but only if nothing in it is uncommitted or unpushed. If you can't, name it in your last message.
6. **Leave no junk.** Logs, screenshots, zips, build output and test output go in a temp folder or a git-ignored
   folder, never beside the projects. If a tool keeps creating a file, add it to `.gitignore` in the same PR.
7. **Codex: git needs access outside the sandbox.** Run every git command that writes (`fetch`, `pull`, `add`,
   `commit`, `switch`, `merge`, `worktree`) with escalated permissions the first time. A git command the sandbox
   cuts off halfway can damage the repo. On "Permission denied" or `index.lock`, stop and report it.
8. **Other agents work here too.** Never stash, reset, commit, move or delete work you didn't make. Never commit
   secrets or `.env` files.
9. **Last message:** list the branch, the PR link, and anything still open.
<!-- END shared-agent-rules -->
