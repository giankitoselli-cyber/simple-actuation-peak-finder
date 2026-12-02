import os
import re
import sys
import numpy as np
import pandas as pd
from scipy.signal import find_peaks, savgol_filter

PERCORSO_INPUT = (
    sys.argv[1]
    if len(sys.argv) > 1
    else input("Inserisci il percorso del file Excel o della cartella da analizzare: ").strip().strip("'\"")
)

# Lascia None per creare automaticamente la cartella 'report_picchi' dentro PERCORSO_INPUT
CARTELLA_OUTPUT = None

# Opzionale: lascia None per riconoscimento automatico ("POSITIVI" o "NEGATIVI")
FORZA_POLARITA = None           # Puoi forzare "NEGATIVI" o "POSITIVI"
DISTANZA_MIN_MANUALE_MS = None  # Lascia None per calcolarla da TIME_ON + TIME_OFF


# ==============================================================================
# FORMATTAZIONE NUMERICA ITALIANA PER EXCEL (VIRGOLA DECIMALE)
# ==============================================================================
def fmt_excel(val, decimals=6):
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "N/D"
    s = f"{float(val):.{decimals}f}".rstrip("0").rstrip(".")
    if s in ("", "-0"):
        s = "0"
    return s.replace(".", ",")


# ==============================================================================
# 1. LETTURA FOGLI EXCEL E METADATI AOLA
# ==============================================================================
def estrai_metadati_aola(testo_header):
    meta = {}
    patterns = {
        "Giorno": r"GIORNO\s+([^\r\n]+)",
        "Data_Ora": r"DATA\s*/\s*ORA\s+([^\r\n]+)",
        "Potenza_Laser": r"POTENZA\s+LA(?:SER)?\s+([^\r\n]+)",
        "Time_ON_ms": r"TIME_ON\s+(\d+(?:[.,]\d+)?)",
        "Time_OFF_ms": r"TIME_OFF\s+(\d+(?:[.,]\d+)?)",
        "Init_Delay_ms": r"INIT_DELAY\s+(\d+(?:[.,]\d+)?)",
        "Guadagno": r"GUADAGNO\s+([^\r\n]+)",
        "Freq_Camp": r"FREQ\s+CAMP\s+([^\r\n]+)",
    }
    for chiave, pat in patterns.items():
        m = re.search(pat, testo_header, flags=re.IGNORECASE)
        if m:
            val = m.group(1).strip()
            meta[chiave] = float(val.replace(",", ".")) if chiave.endswith("_ms") else val
    return meta


def _dividi_ripresa_tempo(df_num):
    """Divide il foglio se Tempo_ms riparte da 0 (più acquisizioni nello stesso foglio)."""
    arr = df_num[["Tempo_ms", "Valore_RAW", "Valore_mV"]].to_numpy()
    if len(arr) == 0:
        return []
    blocchi = []
    corrente = [arr[0]]
    for riga in arr[1:]:
        if riga[0] < corrente[-1][0] - 100.0:
            blocchi.append(np.array(corrente))
            corrente = [riga]
        else:
            corrente.append(riga)
    blocchi.append(np.array(corrente))

    risultati = []
    for b in blocchi:
        if len(b) >= 10:
            df_clean = pd.DataFrame(b, columns=["Tempo_ms", "Valore_RAW", "Valore_mV"])
            df_clean = df_clean.drop_duplicates("Tempo_ms").sort_values("Tempo_ms").reset_index(drop=True)
            risultati.append(df_clean)
    return risultati


def carica_fogli_excel(percorso_excel):
    with open(percorso_excel, "rb") as f:
        magic = f.read(4)
    engine = "openpyxl" if magic == b"PK\x03\x04" else "xlrd"

    fogli_dict = pd.read_excel(percorso_excel, sheet_name=None, header=None, engine=engine)
    fogli_estratti = []

    for nome_foglio, df_raw in fogli_dict.items():
        if df_raw.empty or df_raw.shape[1] < 3:
            continue

        c0 = df_raw.iloc[:, 0].astype(str).str.strip()
        idx_sessioni = df_raw.index[c0.str.contains("NUOVA SESSIONE AOLA", case=False, na=False)].tolist()
        if not idx_sessioni:
            idx_sessioni = [0]

        for k, start_idx in enumerate(idx_sessioni):
            end_idx = idx_sessioni[k + 1] if (k + 1) < len(idx_sessioni) else len(df_raw)
            sub = df_raw.iloc[start_idx:end_idx]

            righe_hdr = []
            for row in sub.head(20).itertuples(index=False):
                pezzi = [str(x).strip() for x in row[:3] if pd.notna(x) and str(x).strip() != ""]
                if pezzi:
                    righe_hdr.append(" ".join(pezzi))
            metadati = estrai_metadati_aola("\n".join(righe_hdr))

            t_num = pd.to_numeric(sub.iloc[:, 0].astype(str).str.replace(",", ".", regex=False), errors="coerce")
            raw_num = pd.to_numeric(sub.iloc[:, 1].astype(str).str.replace(",", ".", regex=False), errors="coerce")
            mv_num = pd.to_numeric(sub.iloc[:, 2].astype(str).str.replace(",", ".", regex=False), errors="coerce")

            df_num = pd.DataFrame({
                "Tempo_ms": t_num,
                "Valore_RAW": raw_num,
                "Valore_mV": mv_num,
            }).dropna()

            sotto_df = _dividi_ripresa_tempo(df_num)
            for idx_s, df_clean in enumerate(sotto_df, 1):
                if len(idx_sessioni) == 1 and len(sotto_df) == 1:
                    etichetta = str(nome_foglio)
                else:
                    etichetta = f"{nome_foglio}_sess{k + 1}_{idx_s}"
                fogli_estratti.append((etichetta, df_clean, metadati))

    if not fogli_estratti:
        raise ValueError(f"Nessun dato numerico valido trovato nei fogli di '{percorso_excel}'.")
    return fogli_estratti


# ==============================================================================
# 2. RICERCA PICCHI A SEGNO UNICO (SOLO POSITIVI O SOLO NEGATIVI)
# ==============================================================================
def trova_picchi_monopolari(df, metadati, forza_polarita=None, distanza_min_ms=None):
    t = df["Tempo_ms"].to_numpy()
    y = df["Valore_mV"].to_numpy()

    # 1. Baseline iniziale prima del primo impulso laser
    init_delay = metadati.get("Init_Delay_ms")
    if init_delay is not None and init_delay > 100:
        mask_base = t < (0.9 * init_delay)
    else:
        mask_base = t < (t[0] + 0.05 * (t[-1] - t[0]))

    baseline = float(np.median(y[mask_base])) if np.any(mask_base) else float(np.median(y[:min(200, len(y))]))
    y_corr = y - baseline

    # 2. Interpolazione a 1 ms + filtro Savitzky-Golay (101 ms) per sopprimere il ronzio a 50 Hz
    t_unif = np.arange(t[0], t[-1] + 1.0, 1.0)
    y_unif = np.interp(t_unif, t, y_corr)
    win_macro = min(101, len(y_unif) if len(y_unif) % 2 == 1 else len(y_unif) - 1)
    if win_macro < 5:
        win_macro = 5
    y_macro = savgol_filter(y_unif, window_length=win_macro, polyorder=2)

    # 3. Scelta automatica polarità (SOLO picchi negativi oppure SOLO picchi positivi)
    if forza_polarita in ("POSITIVI", "NEGATIVI"):
        polarita = forza_polarita
    else:
        esc_neg = abs(np.percentile(y_macro, 1))
        esc_pos = abs(np.percentile(y_macro, 99))
        polarita = "NEGATIVI" if esc_neg > esc_pos else "POSITIVI"

    y_work = -y_macro if polarita == "NEGATIVI" else y_macro

    # 4. Distanza minima tra impulsi laser
    if distanza_min_ms is None:
        t_on = metadati.get("Time_ON_ms")
        t_off = metadati.get("Time_OFF_ms")
        if t_on is not None and t_off is not None and (t_on + t_off) > 0:
            distanza_min_ms = int(0.65 * (t_on + t_off))
        else:
            distanza_min_ms = 1000

    prom_macro = 0.35 * (np.max(y_work) - np.median(y_work))
    pks_unif, _ = find_peaks(y_work, prominence=prom_macro, distance=distanza_min_ms)

    # 5. Estrazione valore sperimentale reale (non filtrato) entro +/- 60 ms
    t_picchi, y_picchi, y_picchi_netti = [], [], []
    for p_idx in pks_unif:
        t_centro = t_unif[p_idx]
        vicini = np.where(np.abs(t - t_centro) <= 60.0)[0]
        if len(vicini) == 0:
            continue
        best_idx = vicini[np.argmin(y[vicini])] if polarita == "NEGATIVI" else vicini[np.argmax(y[vicini])]
        if not t_picchi or t[best_idx] != t_picchi[-1]:
            t_picchi.append(t[best_idx])
            y_picchi.append(y[best_idx])
            y_picchi_netti.append(y[best_idx] - baseline)

    return {
        "polarita": polarita,
        "baseline_mV": baseline,
        "t_picchi": np.array(t_picchi),
        "y_picchi": np.array(y_picchi),
        "y_picchi_netti": np.array(y_picchi_netti),
    }


# ==============================================================================
# 3. STAMPA E SALVATAGGIO IN FORMATO COPIABILE SU EXCEL (VIRGOLA + TAB)
# ==============================================================================
def elabora_excel(percorso_excel, cartella_out):
    os.makedirs(cartella_out, exist_ok=True)
    nome_file = os.path.basename(percorso_excel)
    nome_base = os.path.splitext(nome_file)[0]

    fogli = carica_fogli_excel(percorso_excel)
    risultati_riepilogo = []

    for idx_foglio, (nome_foglio, df_foglio, metadati) in enumerate(fogli, start=1):
        res = trova_picchi_monopolari(
            df_foglio,
            metadati,
            forza_polarita=FORZA_POLARITA,
            distanza_min_ms=DISTANZA_MIN_MANUALE_MS,
        )

        t_p = res["t_picchi"]
        y_p = res["y_picchi"]
        y_net = res["y_picchi_netti"]
        polarita = res["polarita"]

        media_picchi = float(np.mean(y_p)) if len(y_p) > 0 else np.nan
        std_picchi = float(np.std(y_p)) if len(y_p) > 0 else np.nan
        media_netta = float(np.mean(y_net)) if len(y_net) > 0 else np.nan

        intestazione = [
            "==========================================================================",
            f"FILE:\t{nome_file}\tFOGLIO:\t{nome_foglio} ({idx_foglio}/{len(fogli)})",
            f"Data / Ora:\t{metadati.get('Data_Ora', 'N/D')}",
            f"Potenza Laser:\t{metadati.get('Potenza_Laser', 'N/D')}",
            f"Tipo Picchi:\tSOLO {polarita}",
            f"Numero Picchi:\t{len(y_p)}",
            f"Baseline_mV:\t{fmt_excel(res['baseline_mV'], 6)}",
            f"Media_Picchi_mV:\t{fmt_excel(media_picchi, 6)}",
            f"Dev_Std_mV:\t{fmt_excel(std_picchi, 6)}",
            f"Media_Netta_mV:\t{fmt_excel(media_netta, 6)}",
            "--------------------------------------------------------------------------",
            "TABELLA COPIABILE SU EXCEL (3 COLONNE):",
            "Tempo_ms\tValore_mV\tNetto_mV",
        ]

        # Righe tab-separated con virgola decimale: copiabili su 3 colonne in Excel
        righe_tabella = [
            f"{fmt_excel(t_p[i], 2)}\t{fmt_excel(y_p[i], 6)}\t{fmt_excel(y_net[i], 6)}"
            for i in range(len(y_p))
        ]

        # Blocco colonna singola: solo i valori dei picchi + media in fondo
        blocco_colonna_singola = [
            "--------------------------------------------------------------------------",
            "SOLO VALORI PICCHI (COPIABILE IN COLONNA SINGOLA EXCEL):",
            *[fmt_excel(v, 6) for v in y_p],
            f"Media:\t{fmt_excel(media_picchi, 6)}",
            "==========================================================================",
        ]

        output_completo = "\n".join(intestazione + righe_tabella + blocco_colonna_singola)
        print("\n" + output_completo)

        nome_foglio_sicuro = re.sub(r'[\\/*?:"<>|]', "_", str(nome_foglio)).strip()
        suffisso = f"_{nome_foglio_sicuro}" if len(fogli) > 1 else ""
        file_txt = os.path.join(cartella_out, f"{nome_base}{suffisso}_picchi.txt")
        with open(file_txt, "w", encoding="utf-8") as f:
            f.write(output_completo + "\n")

        # Riga per il riepilogo generale (tutti i numeri con virgola)
        riga_riep = {
            "File_Excel": nome_file,
            "Foglio": nome_foglio,
            "Data_Ora": metadati.get("Data_Ora", "N/D"),
            "Potenza_Laser": metadati.get("Potenza_Laser", "N/D"),
            "Tipo_Picchi": polarita,
            "N_Picchi": len(y_p),
            "Media_Picchi_mV": fmt_excel(media_picchi, 6),
            "Dev_Std_mV": fmt_excel(std_picchi, 6),
            "Media_Netta_mV": fmt_excel(media_netta, 6),
            "Baseline_mV": fmt_excel(res["baseline_mV"], 6),
        }
        # Aggiunge anche ogni singolo picco in una colonna dedicata (Picco_1, Picco_2, ...)
        for i, val in enumerate(y_p, start=1):
            riga_riep[f"Picco_{i}"] = fmt_excel(val, 6)

        risultati_riepilogo.append(riga_riep)

    return risultati_riepilogo


if __name__ == "__main__":
    if os.path.isdir(PERCORSO_INPUT):
        cartella_dest = CARTELLA_OUTPUT or os.path.join(PERCORSO_INPUT, "report_picchi")
        lista_excel = sorted([
            os.path.join(PERCORSO_INPUT, fn)
            for fn in os.listdir(PERCORSO_INPUT)
            if not fn.startswith((".", "~$"))
            and fn.lower().endswith((".xlsx", ".xls"))
        ])

        if not lista_excel:
            raise FileNotFoundError(f"Nessun file Excel (.xlsx / .xls) trovato in '{PERCORSO_INPUT}'.")

        print(f"Trovati {len(lista_excel)} file Excel in '{PERCORSO_INPUT}'. Avvio elaborazione...")
        tutti_riepiloghi = []

        for percorso in lista_excel:
            try:
                tutti_riepiloghi.extend(elabora_excel(percorso, cartella_dest))
            except Exception as exc:
                print(f"\n[ERRORE] {os.path.basename(percorso)}: {exc}")

        if tutti_riepiloghi:
            df_riep = pd.DataFrame(tutti_riepiloghi)
            file_riep = os.path.join(cartella_dest, "riepilogo_generale.txt")
            df_riep.to_csv(file_riep, sep="\t", index=False)
            print(f"\nTutti i report discreti e il riepilogo sono stati salvati in:\n{os.path.abspath(cartella_dest)}")

    elif os.path.isfile(PERCORSO_INPUT):
        cartella_dest = CARTELLA_OUTPUT or os.path.join(os.path.dirname(PERCORSO_INPUT), "report_picchi")
        elabora_excel(PERCORSO_INPUT, cartella_dest)
        print(f"\nReport salvato in:\n{os.path.abspath(cartella_dest)}")
    else:
        raise FileNotFoundError(f"Percorso non trovato: '{PERCORSO_INPUT}'")