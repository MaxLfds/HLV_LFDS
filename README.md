# AccessApp

Gestionale sviluppato in Microsoft Access con versionamento GitHub.

## Struttura progetto
- `database/working`: file database di lavoro
- `src/forms/exported_txt`: export testuale delle form
- `src/forms/codebehind`: codice VBA delle form
- `src/classes/entities`: classi entity
- `src/classes/repositories`: repository dati
- `src/classes/runners`: esecutori operazioni
- `src/modules/standard`: moduli standard VBA
- `src/queries`: query esportate
- `src/reports`: report esportati
- `src/macros`: macro esportate
- `src/tables`: documentazione tabelle

## Workflow
1. Lavorare nel file `.accdb`
2. Eseguire export oggetti
3. Eseguire commit Git
4. Usare Codex sui file esportati

## Convenzioni naming
- `frm_` = form
- `rpt_` = report
- `qry` = query
- `c` = classi
- `m` = moduli standard