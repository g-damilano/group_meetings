# Existing Windows installations

This branch reorganises the reusable, offline planner. It is **not an in-place update** for an existing scheduled installation. The old live mailers, their local template configuration, and the older Python port were removed from the current source tree, not moved into the reusable runtime. Historical content remains in Git history; this is not a history rewrite.

## If you already run this on a schedule

- Keep the existing deployment directory and Task Scheduler actions unchanged. Do not pull the new layout into a checkout that a task points to.
- Identify the currently deployed checkout or installation and keep its own configuration and version. The last mixed-layout repository snapshot is the commit immediately after PR #144, `890ccc11477aca1d48d6cae49f38d063645ba9cb`. It includes the previously merged weekend guard. A Git revision is not a copy of deployment-only local inputs.
- Do not replace a live launcher with `automation/Scaffold.vbs`. Its Group Meetings and Induction routes deliberately run offline. Its watchdog is report-only. There is no live bridge or deployment migration in this change.
- Before moving any scheduled installation, verify the task's script path, working directory, runtime and private configuration in a separate migration. Test with fictional recipients first; an offline pass does not certify live Outlook behavior.

## Where the former files belong

| Former root material | New treatment |
|---|---|
| Legacy group meeting, induction and watchdog scripts and helpers | Kept in the historical snapshot, separate from this branch's reusable planners. |
| Local templates, mail and spreadsheets | Keep private, outside the source tree. Use synthetic inputs from `automation/examples` in tests. |
| Older Python mailer port | Historical prototype. Python in the current tree verifies the planner, not a replacement Outlook transport. |
| Compatibility information | See the [Group Meetings comparison](../automation/docs/GROUP_MEETINGS_COMPATIBILITY_MAP.md) and [migration map](../automation/migration/legacy_alternate_map.json). |

Nothing in this repository change sends mail, updates a production workbook, or changes Task Scheduler.
