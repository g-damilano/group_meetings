# Existing Windows installations

The maintained offline planners now live under [automation/](../automation/). The existing live mailers, dependencies, and `scaffold/` are retained at their previous paths for compatibility. This repository change does not migrate any scheduled installation.

- Keep existing Task Scheduler actions and private configuration. Do not repoint a live job at the offline planner. It previews only and its watchdog is report-only.
- If you already prepared preview inputs in `scaffold/my-inputs/`, the previous launcher still reads them. Copy that folder locally to `automation/my-inputs/` to use the new launcher or pass the old paths explicitly using the [command reference](../docs/FUNCTION_INDEX.md). Nothing is moved or overwritten automatically.
- To distribute the reusable planner, use the [preview package export procedure](../automation/docs/RELEASE_EXPORT_PLAN.md), not a copy of the entire repository. Existing live materials are not part of that package.
- Before future live migration, confirm the task's script path, working directory, runtime and private configuration. Passing offline tests does not certify live Outlook behaviour.