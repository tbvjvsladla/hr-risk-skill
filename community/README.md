# HR Risk Review

HR Risk Review is the Community edition of the HR Risk Dashboard project. It helps adult HR and operations staff review aggregate workforce indicators and prepare reports for human review. It uses user-provided, non-identifying team summaries and returns Markdown in the Claude conversation. The plugin ships two text-only skills and has no scripts, connectors, or external services.

- **[HR Risk Analysis](skills/hr-risk-analysis/SKILL.md)** checks a team summary for completeness, compares confirmed indicators across compatible periods, and drafts questions for human review.
- **[HR Risk Dashboard](skills/hr-risk-dashboard/SKILL.md)** turns a reviewed aggregate summary into a publication checklist and a shareable Markdown table.

## Try it

- “집계 기준이 같은 A팀의 4월과 5월 초과근무 평균은 12시간과 15시간이고, 각 월 집계 인원은 8명입니다. 어떤 점을 확인해야 할까요?”
- “부서 단위의 고위험 건수와 집계 인원으로 공유용 요약을 작성해 주세요. 집계 인원이 5명 미만인 부서는 가려 주세요.”
- “개인 행 없이 부서별 월간 수치와 누락된 지표를 보고용 Markdown으로 정리해 주세요.”

## Data handling

Use synthetic data or non-identifying aggregates that you are authorized to share with Claude. Exclude names, employee IDs, pseudonymous employee rows, sensitive attributes, and original personnel workbooks. Groups with fewer than five contributing people are suppressed as a minimum precaution, including when totals or overlapping categories could reveal suppressed values.

The plugin has no independent data storage or retention schedule. Inputs and responses remain subject to the user's Claude settings and Anthropic's applicable policies. The output is for team-level review. Keep individual hiring, evaluation, compensation, disciplinary, and termination decisions outside this workflow.

The [GitHub release](https://github.com/tbvjvsladla/hr-risk-skill/releases/tag/hr-plugin--v0.1.1) is the separately installed edition with local Excel processing and automated HTML dashboard generation.

MIT licensed.
