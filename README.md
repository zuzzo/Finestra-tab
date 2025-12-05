# Finestra Tabs Prototype

Prototype per l'interfaccia a schede trasparenti sul desktop Windows.

## Requisiti

- Python 3.11+
- Dipendenze dal file `requirements.txt` (installazione: `pip install -r requirements.txt`)

## Avvio

```bash
python -m app.main
```

Oppure, senza toccare le ExecutionPolicy di PowerShell:

```
run.cmd
```

Se vuoi usare PowerShell con il venv:

```
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\run.ps1
```

## Stato attuale

- Finestra frameless con sfondo trasparente.
- Linguette cliccabili per aprire/chiudere le schede.
- Pannelli semi-trasparenti con contenuto segnaposto.

Passi futuri: aggancio al desktop, gestione icone reali e salvataggio configurazione.
