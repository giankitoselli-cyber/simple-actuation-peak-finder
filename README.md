# Actuation Peak Finder

Pipeline in Python per l'analisi automatizzata in batch di tracciati piezoelettrici acquisiti in regime di **attuazione semplice** (impulsi laser singoli o ciclici ON/OFF).

A differenza dell'analisi in regime oscillatorio continuo, i segnali di attuazione semplice sono caratterizzati da transitori monopolari (esclusivamente positivi o esclusivamente negativi a seconda del verso di piegamento e della polarizzazione del trasduttore). Lo script estrae automaticamente i metadati sperimentali dall'intestazione *AOLA*, isola le singole sessioni e misura l'ampiezza reale di ciascun evento attuativo.

---

## Principio di funzionamento

Per ogni foglio di lavoro e per ciascuna sessione rilevata, lo script esegue cinque passaggi:

1. **Parsing dei metadati AOLA e separazione delle sessioni:** legge automaticamente i parametri registrati nell'intestazione (`Data/Ora`, `Potenza Laser`, `TIME_ON`, `TIME_OFF`, `INIT_DELAY`, `Guadagno`, `Freq Camp`) e suddivide in blocchi indipendenti eventuali fogli contenenti più acquisizioni (`NUOVA SESSIONE AOLA` o ripartenze dell'asse temporale `Tempo_ms`).
2. **Calcolo della linea di base (*baseline*):** determina il livello di riferimento pre-stimolo calcolando la mediana della tensione prima del primo impulso laser (`t < 0.9 * INIT_DELAY`, oppure sul primo 5% del tracciato in assenza di ritardo iniziale).
3. **Ricampionamento e filtro Savitzky-Golay:** interpola il segnale su una griglia uniforme a **1000 Hz** ($\Delta t = 1\text{ ms}$) e applica un filtro polinomiale di Savitzky-Golay (finestra di **101 ms**, ordine 2) per sopprimere il ronzio di rete a **50 Hz** preservando il profilo dell'impulso transitorio.
4. **Rilevamento automatico di polarità e picchi:**
   - Confronta il 1° e il 99° percentile del segnale filtrato per stabilire autonomamente se gli eventi attuativi sono `POSITIVI` o `NEGATIVI` (sovrascrivibile manualmente).
   - Imposta la distanza minima tra picchi consecutivi a $0.65 \cdot (\text{TIME\_ON} + \text{TIME\_OFF})$ e ricerca i massimi locali sul segnale macro-filtrato.
5. **Ancoraggio al tracciato sperimentale grezzo:** ricerca l'estremo locale direttamente sui dati non filtrati (`Valore_mV`) entro una finestra di $\pm 60\text{ ms}$ attorno a ciascun picco rilevato, restituendo sia il valore assoluto sia il valore netto rispetto alla baseline (`Netto_mV`).

---

## Installazione

```bash
git clone [https://github.com/giankitoselli-cyber/actuation-peak-finder.git](https://github.com/giankitoselli-cyber/actuation-peak-finder.git)
cd actuation-peak-finder
pip install -r requirements.txt
```

---

## Utilizzo

Passando il percorso di un singolo file Excel (`.xlsx` / `.xls`) o di un'intera cartella da terminale:

```bash
python peak_finder.py ./sample_data
```

Avviando lo script senza argomenti (`python peak_finder.py`), il percorso può essere inserito o trascinato direttamente nella finestra del terminale.

### Parametri configurabili (`peak_finder.py`)

| Parametro | Default | Descrizione |
| :--- | :--- | :--- |
| `CARTELLA_OUTPUT` | `None` | Cartella di destinazione (`None` crea `report_picchi/` nella directory di input) |
| `FORZA_POLARITA` | `None` | Rilevamento automatico (`None`), oppure forzatura a `"POSITIVI"` o `"NEGATIVI"` |
| `DISTANZA_MIN_MANUALE_MS` | `None` | Distanza minima in $\text{ms}$ tra picchi (`None` = calcolata da `TIME_ON + TIME_OFF`) |

---

## Output generati

Nella sottocartella `report_picchi/` vengono salvati:

- **`<nome_file>[_<foglio>]_picchi.txt`:** report dettagliato per ciascun tracciato con metadati sperimentali, statistiche (media, deviazione standard, media netta, baseline), tabella a 3 colonne (`Tempo_ms`, `Valore_mV`, `Netto_mV`) e lista in colonna singola pronte per l'incollaggio diretto in Excel (separatore decimale a virgola).
- **`riepilogo_generale.txt`:** tabella cumulativa tab-separated di tutti i file elaborati, comprensiva dei valori dei singoli picchi (`Picco_1`, `Picco_2`, ...).

---

## Licenza

Distribuito sotto licenza **MIT**.