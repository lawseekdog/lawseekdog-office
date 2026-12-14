# LawSeekDog Office

This fork embeds a browser document editor. The host talks to the editor through
`office:*` messages. For changes to that interface check `lib/lawseekdog/`, its
host consumers and `test/unit/lawseekdog-tools.test.ts`. Use
`test/e2e/office-tools.spec.ts` for changed browser interactions.

For cross-repo architecture, ownership, contracts or deployment consult the relevant sections of
`lawseekdog-agent-skills/workspace-guidance/LAWSEEKDOG-WORKSPACE-GUIDANCE.md`.
Use the upstream v9 changelogs only for relevant editor history. Upstream
publishing instructions apply only to upstream. For documentation changes
check affected references and `git diff --check`.
