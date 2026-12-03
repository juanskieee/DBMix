# DBMix development rules

## Keep code simple

- Do not overcomplicate or over-engineer the code. Prefer the smallest clear change that solves the actual problem.
- Write beginner-friendly, debug-friendly C# using descriptive names, ordinary loops, straightforward control flow, and the project's existing conventions.
- Avoid unnecessary abstractions, helper layers, design patterns, dependencies, background jobs, caching, and parallelism unless a demonstrated need justifies them.
- Use short comments to explain non-obvious decisions and why they are needed. Make test and troubleshooting commands include comments explaining what they do.
- Keep fixes focused. Do not refactor unrelated working features or change the existing workflow, data, or output without a reason.
- Preserve existing error handling and make diagnostic messages useful without logging credentials or sensitive data.
- For performance work, identify the bottleneck, measure before and after using the same workload, and report actual results. Do not claim a speedup without evidence.

## Git workflow

- Treat GitHub main as the shared baseline. Check the current main before starting.
- Make changes on a separate branch and open a pull request for review; do not push directly to main.
- After merging a pull request, synchronize local main before beginning another change.

## DBMix project safeguards

- Preserve the existing Windows Forms and .NET Framework 4.8 project conventions. Do not change database schemas, stored procedures, or production configuration without explicit approval.
- Keep credentials and private infrastructure details out of commits, issues, and pull requests.
- Use Official Chat #1 for test results and development coordination. Clearly distinguish reviewed code from locally tested behavior.
- After a PR is merged, run `git sync` from a clean local `main` branch. The alias is configured locally with `git config --local alias.sync "pull --ff-only --no-rebase origin main"`.
