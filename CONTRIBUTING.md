# Contributing

These skills are meant to **improve with use**. Each skill tells Claude to notice lessons while
working (a correction, a workaround, a new application quirk, a missed trigger), finish the task,
and then propose the improvement (`plugins/office-skills/references/common.md` §6).

## Flow for every change

1. **Edit the source**, never an installed copy (`~/.claude/plugins/cache/` is replaced on update).
2. If you work with Claude, have it load the `skill-creator` skill before touching a `SKILL.md`.
3. Follow [`docs/CONTRACT.md`](docs/CONTRACT.md).
4. **Add a test that protects the change**: an eval case or grader in
   `plugins/office-skills/evals/`, a trigger phrase, or a check in
   `plugins/office-skills/scripts/selftest`.
5. Bump `version` in `plugins/office-skills/.claude-plugin/plugin.json` and add an entry to
   [`CHANGELOG.md`](CHANGELOG.md).
6. Run, and keep green:
   - `plugins/office-skills/scripts/selftest`
   - `claude plugin validate . --strict`
   - `tests/privacy_scan.sh` (no personal paths, names or document metadata)
   - the evals of the skill you touched (`cd plugins/office-skills && claude plugin eval --case '<skill>-*'`)
7. Reload: `/reload-plugins` for a local marketplace; for a git marketplace,
   `/plugin marketplace update` and `/plugin update office-skills@claude-office-skills`.
8. Open a pull request.

## Generalise before committing

Lessons come from real use and often contain personal details: names, folders, clients,
corporate templates. **Never commit a real document or template**; build test inputs with
`plugins/office-skills/evals/_inputs/make_template.py`, pandoc or python libraries. Personal
preferences belong in the user's `config.env`.
