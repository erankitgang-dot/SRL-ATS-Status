# SRL ATS status

Checks every SRL automated total station (SP7, SP7A, SP8, SP9, SP10, SP10A) every 2 hours (each run starts the next one; GitHub's timer is a backup)
through the TopoEverywhere API and publishes a status page with GitHub Pages.

- Working: last reading under 2 h ago
- Late: 2-6 h
- Not working: over 6 h

The API key is the repository secret `UBY_API_KEY` (never put it in a file here).
History of every check: `Log/ATS_Status_History.csv`.
Run a check now: Actions > SRL ATS status > Run workflow.
