# Research Automation Toolkit

A reusable template for client research projects: Claude Code skills that run the research process, plus Python generators that turn the results into consistent Excel, PDF and Markdown reports.

It covers market benchmarking, cost and supplier comparison, equipment sourcing, due diligence and candidate search. No client data lives in this repository: the client profile and source materials are excluded by `.gitignore`.

> The skills, folder names and report templates are written in Russian, because the toolkit was built for a Russian-speaking team.

## How a project runs

1. Copy or clone the template into a folder for one client and open Claude Code there.
2. Ask the first real research question. There is no separate setup step.
3. If `client-profile.md` does not exist yet, the `research` skill runs a short intake interview (4–5 questions: who the client is, focus, categories, geography, hard constraints) and saves the answers from `client-profile.template.md`.
4. On every next request the skill reads the profile as context and does not ask again what is already there. The profile can be updated at any time.
5. Before collecting data, the skill proposes the method and the shape of the result and waits for confirmation ("form first, then research").

## Structure

```text
.claude/skills/
├── research/                      methodology: rules, intake, file formats
│   ├── SKILL.md                   entry point and router
│   ├── references/
│   │   ├── intake.md              intake interview and client profile
│   │   ├── market-research.md     market benchmarking
│   │   ├── sourcing-comparison.md cost, suppliers, packaging and production
│   │   ├── equipment-research.md  equipment suppliers
│   │   ├── tz-form-format.md      brief + Excel form before the research
│   │   └── final-report-format.md Excel + PDF + MD final report
│   └── scripts/
│       ├── build_tz_form.py       brief + form generator
│       ├── build_final_report.py  final report generator
│       ├── _archive.py            archives previous versions on regeneration
│       └── example_*.json         sample inputs
└── research-deliverables/
    └── SKILL.md                   packaging results for the client (md / HTML / Excel / zip)

client-profile.template.md          client profile template (the real profile stays out of git)
источники/                          client inputs: chats, links, exports, client brief
deliverables/                       created on first report generation, out of git
```

## Automatic archiving

Before writing new files, `build_tz_form.py` and `build_final_report.py` find the previous version on the same topic and move it to the archive folder, so nothing is overwritten silently.

## Client-specific changes

The files in `references/` are the shared methodology. Client-specific columns, terminology and constraints belong in `client-profile.md`, so the template stays reusable for the next project. Change `references/` only when the method should change for every future project.

## Stack

Claude Code skills · Python · openpyxl · reportlab · python-docx · Markdown
