# Incident Filler (GUI)

A lightweight Tkinter tool to paste AI-generated incident data and fill a Word (.docx) incident report template.

## Quick Start

- Requirements: `pip install python-docx`
- Run: `python incident_filler_gui.py`
- Default template: `Incident Report Blank format.docx` (auto-selected if present next to the script)

### Build a standalone EXE (Windows)

- Ensure Python and pip are installed.
- In this folder, run: `build_exe.bat`
- Output: `dist/IncidentFiller/IncidentFiller.exe`
- The EXE bundles the sample template and documentation. When running, the app will copy the sample template to the current folder if it’s not present, and pre-select it.

## How To Use

1) Template
   - If `Incident Report Blank format.docx` exists in the same folder, it is pre-filled in the Template box.
   - Otherwise, click `Browse...` and choose your `.docx` template (not `.doc`).

2) Paste Response
   - Paste key=value lines or a JSON object into the big text box.
   - Recommended key=value format (numbers only for risk):

     Date of Incident = DD/MM/YYYY
     Time of Incident = HH:MM
     Location of Incident = ...
     Name and role of other person(s) involved (witness, victim, etc) = ...
     Brief details of incident/accident = Provide a comprehensive, detailed narrative (not brief): who/what/when/where/why/how, sequence of events, injuries/damage, immediate context.
     Detail action taken / control measures implemented or planned (e.g., updated post-accident / incident Health and Safety risk assessment, care plan and / or person-centred risk assessment; staff briefing and/ or team meeting held): = Action A; Action B; Action C.
     Reflections on incident? Any lessons learned? Strategies for avoiding similar incidents in the future? = 1–3 sentences.
     impact = 1-5
     likelihood = 1-5

   - Notes:
     - Blank values are accepted (e.g., `Some Key =`)
     - The long "Detail action taken..." key is recognized with or without the final colon.
     - Variants for Risk Score label are handled automatically.

3) Run
   - Click `Run`. The app generates a new file named `<TemplateName> - filled.docx` next to the chosen template and opens it.

## What Gets Filled

- Right-of labels: writes into the first blank cell to the right on the same row.
  - Date of Incident, Time of Incident, Location of Incident, Others Involved
  - Reflections on incident? Any lessons learned? Strategies for avoiding similar incidents in the future?
  - Risk Score (auto-computed from impact and likelihood if not provided)

- Below labels: writes into the cell directly below the label.
  - Brief details of incident/accident (detailed narrative, not brief)
  - Detail action taken / control measures implemented or planned (...)

- Risk Bands & Severity:
  - Places ticks for Impact and Likelihood bands 1–5.
  - Writes Risk Score to the right of the label using smart placement.
  - Places the Severity tick (LOW / MODERATE / HIGH) in the correct blank cell between the LOW and HIGH labels without overwriting labels.

## Tips & Troubleshooting

- If a label in your template differs slightly (spacing/punctuation), share the exact cell text and we can add a tolerant variant.
- `.doc` files are not supported — convert to `.docx`.
- If the filled file doesn’t open automatically, you can find it next to the template (`<name> - filled.docx`).

## Security & Scope

- The app only writes to known, whitelisted fields. Any extra pasted keys are ignored.
- It never overwrites label cells; it targets blank data cells using a "smart right-of" strategy and a severity-aware placement routine.
