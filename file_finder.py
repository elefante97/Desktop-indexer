"""
file_finder.py

App unificata: Cerca · Indicizza · Visualizza · Configurazione filtri.
Richiede: pip install customtkinter anthropic pdfplumber python-docx openpyxl

Variabile d'ambiente necessaria per il tab Indicizza:
    ANTHROPIC_API_KEY=sk-...
"""

import fnmatch
import json
import os
import platform
import sqlite3
import subprocess
import threading
from dataclasses import dataclass, field, asdict
from pathlib import Path
from tkinter import ttk

import customtkinter as ctk

# ---------------------------------------------------------------------------
# Tema grafico
# ---------------------------------------------------------------------------
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

DB_PATH     = Path(__file__).parent / "archivio_desktop.db"
CONFIG_PATH = Path(__file__).parent / "config.json"


# ===========================================================================
# Dataclass: configurazione filtri (serializzabile in JSON)
# ===========================================================================
@dataclass
class ConfigFiltro:
    """
    Configurazione persistente dei filtri di indicizzazione.

    Campi:
        filtro_attivo      : se False, indicizza tutto il Desktop senza filtri
        parola_chiave      : termine cercato nel nome della cartella (contenimento)
        case_sensitive     : se True il match rispetta le maiuscole
        cartelle_escluse   : nomi/pattern (fnmatch) sempre esclusi
        estensioni_escluse : estensioni da ignorare (es. [".lnk", ".bat"])
    """
    filtro_attivo:     bool      = False
    parola_chiave:     str       = ""
    case_sensitive:    bool      = False
    cartelle_escluse:  list[str] = field(default_factory=list)
    estensioni_escluse: list[str] = field(default_factory=lambda: [
        ".lnk", ".bat", ".sh", ".py"
    ])

    # --- Persistenza ---

    def salva(self, path: Path = CONFIG_PATH) -> None:
        path.write_text(
            json.dumps(asdict(self), indent=2, ensure_ascii=False),
            encoding="utf-8",
        )

    @classmethod
    def carica(cls, path: Path = CONFIG_PATH) -> "ConfigFiltro":
        if not path.exists():
            return cls()
        try:
            dati = json.loads(path.read_text(encoding="utf-8"))
            return cls(**dati)
        except Exception:
            return cls()

    # --- Logica di matching ---

    def cartella_inclusa(self, nome_cartella: str) -> bool:
        """
        Decide se una cartella del Desktop deve essere scansionata.

        Ordine di valutazione:
        1. Filtro disattivo → sempre True
        2. Cartella in cartelle_escluse (fnmatch, sempre case-insensitive) → False
        3. Parola chiave vuota → True
        4. Parola chiave contenuta nel nome → rispetta case_sensitive
        """
        if not self.filtro_attivo:
            return True

        # Esclusioni (fnmatch, sempre case-insensitive per le esclusioni)
        nome_lower = nome_cartella.lower()
        for pattern in self.cartelle_escluse:
            if fnmatch.fnmatch(nome_lower, pattern.lower()):
                return False

        # Nessuna parola chiave → includi tutto il non-escluso
        if not self.parola_chiave.strip():
            return True

        # Match parola chiave con rispetto del flag case_sensitive
        if self.case_sensitive:
            return self.parola_chiave in nome_cartella
        else:
            return self.parola_chiave.lower() in nome_cartella.lower()

    def estensione_ignorata(self, ext: str) -> bool:
        return ext.lower() in [e.lower() for e in self.estensioni_escluse]


# ===========================================================================
# Classe: gestisce creazione e query sul database
# ===========================================================================
class GestoreDatabase:
    """
    Gestisce la connessione SQLite e le operazioni sul database.
    Schema condiviso con DesktopIndexerAI.
    """

    def __init__(self, db_path: Path = DB_PATH) -> None:
        self.db_path = db_path

    def inizializza(self) -> None:
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.execute("""
                CREATE TABLE IF NOT EXISTS file_indicizzati (
                    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
                    nome_file           TEXT    NOT NULL,
                    percorso            TEXT    NOT NULL UNIQUE,
                    categoria           TEXT,
                    estensione          TEXT,
                    dimensione_bytes    INTEGER,
                    data_modifica       TEXT,
                    data_indicizzazione TEXT DEFAULT (datetime('now')),
                    contenuto_testo     TEXT
                )
            """)
            conn.execute("""
                CREATE VIRTUAL TABLE IF NOT EXISTS fts_file
                USING fts5(
                    nome_file, contenuto_testo, categoria,
                    content='file_indicizzati', content_rowid='id'
                )
            """)
            conn.execute("""
                CREATE TRIGGER IF NOT EXISTS fts_insert
                AFTER INSERT ON file_indicizzati BEGIN
                    INSERT INTO fts_file(rowid, nome_file, contenuto_testo, categoria)
                    VALUES (new.id, new.nome_file, new.contenuto_testo, new.categoria);
                END
            """)
            conn.execute("""
                CREATE TRIGGER IF NOT EXISTS fts_delete
                AFTER DELETE ON file_indicizzati BEGIN
                    INSERT INTO fts_file(fts_file, rowid, nome_file, contenuto_testo, categoria)
                    VALUES ('delete', old.id, old.nome_file, old.contenuto_testo, old.categoria);
                END
            """)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS log_spostamenti (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    percorso_da TEXT NOT NULL,
                    percorso_a  TEXT NOT NULL,
                    data_ora    TEXT DEFAULT (datetime('now'))
                )
            """)
            conn.commit()

    def cerca(self, parola_chiave: str) -> list[tuple]:
        if not self.db_path.exists():
            return []
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.execute("""
                SELECT fi.nome_file, fi.percorso, fi.categoria
                FROM file_indicizzati fi
                WHERE fi.id IN (SELECT rowid FROM fts_file WHERE fts_file MATCH ?)
                ORDER BY fi.categoria, fi.nome_file
            """, (parola_chiave,))
            return cursor.fetchall()

    def albero(self) -> dict:
        if not self.db_path.exists():
            return {}
        with sqlite3.connect(self.db_path) as conn:
            righe = conn.execute("""
                SELECT categoria, nome_file, percorso,
                       estensione, dimensione_bytes, data_modifica
                FROM file_indicizzati
                ORDER BY categoria, nome_file
            """).fetchall()
        risultato: dict = {}
        for cat, nome, percorso, ext, dim, data_mod in righe:
            cat = cat or "Senza categoria"
            risultato.setdefault(cat, []).append({
                "nome": nome, "percorso": percorso,
                "estensione": ext or "",
                "dimensione_bytes": dim or 0,
                "data_modifica": data_mod or "—",
            })
        return risultato

    def statistiche(self) -> dict:
        if not self.db_path.exists():
            return {"totale": 0, "categorie": 0, "ultimo_aggiornamento": "—"}
        with sqlite3.connect(self.db_path) as conn:
            totale    = conn.execute("SELECT COUNT(*) FROM file_indicizzati").fetchone()[0]
            categorie = conn.execute(
                "SELECT COUNT(DISTINCT categoria) FROM file_indicizzati").fetchone()[0]
            ultimo    = conn.execute(
                "SELECT MAX(data_indicizzazione) FROM file_indicizzati").fetchone()[0] or "—"
        return {"totale": totale, "categorie": categorie, "ultimo_aggiornamento": ultimo}


# ===========================================================================
# Classe: apre file cross-platform con gestione errori
# ===========================================================================
class ApritorFile:
    @staticmethod
    def apri(percorso: str) -> str | None:
        path = Path(percorso)
        if not path.exists():
            return f"File non trovato:\n{percorso}"
        try:
            sistema = platform.system()
            if sistema == "Windows":
                os.startfile(percorso)
            elif sistema == "Darwin":
                subprocess.Popen(["open", percorso])
            else:
                subprocess.Popen(["xdg-open", percorso])
            return None
        except Exception as e:
            return f"Impossibile aprire il file:\n{e}"


# ===========================================================================
# Tab CERCA
# ===========================================================================
class TabCerca(ctk.CTkFrame):
    def __init__(self, parent, db: GestoreDatabase) -> None:
        super().__init__(parent, fg_color="transparent")
        self.db = db
        self._costruisci_ui()

    def _costruisci_ui(self) -> None:
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        sf = ctk.CTkFrame(self, fg_color="transparent")
        sf.grid(row=0, column=0, padx=16, pady=(16, 8), sticky="ew")
        sf.grid_columnconfigure(0, weight=1)

        self.entry_ricerca = ctk.CTkEntry(
            sf, placeholder_text="Cerca per nome, contenuto o categoria…",
            font=ctk.CTkFont(size=14), height=40)
        self.entry_ricerca.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.entry_ricerca.bind("<Return>", lambda _: self._avvia_ricerca())

        ctk.CTkButton(sf, text="Cerca", width=110, height=40,
                      command=self._avvia_ricerca).grid(row=0, column=1)

        self.risultati_frame = ctk.CTkScrollableFrame(self, label_text="Risultati")
        self.risultati_frame.grid(row=1, column=0, padx=16, pady=(0, 16), sticky="nsew")
        self.risultati_frame.grid_columnconfigure(0, weight=1)

    def aggiorna_dopo_indicizzazione(self) -> None:
        if self.entry_ricerca.get().strip():
            self._avvia_ricerca()

    def _avvia_ricerca(self) -> None:
        parola = self.entry_ricerca.get().strip()
        if not parola:
            return
        self._pulisci()
        self._msg("Ricerca in corso…", "gray")
        threading.Thread(target=self._thread, args=(parola,), daemon=True).start()

    def _thread(self, parola: str) -> None:
        try:
            if not self.db.db_path.exists():
                self.after(0, self._msg,
                           "Database non trovato. Esegui prima l'indicizzazione.", "orange")
                return
            r = self.db.cerca(parola)
            self.after(0, self._mostra, r)
        except sqlite3.OperationalError as e:
            self.after(0, self._msg, f"Errore database: {e}", "red")

    def _pulisci(self) -> None:
        for w in self.risultati_frame.winfo_children():
            w.destroy()

    def _msg(self, testo: str, colore: str = "gray") -> None:
        self._pulisci()
        ctk.CTkLabel(self.risultati_frame, text=testo,
                     font=ctk.CTkFont(size=13, slant="italic"),
                     text_color=colore).pack(pady=16)

    def _mostra(self, risultati: list[tuple]) -> None:
        self._pulisci()
        n = len(risultati)
        self.risultati_frame.configure(
            label_text=f"Risultati — {n} file trovati" if n else "Risultati")
        if not risultati:
            self._msg("Nessun file trovato.")
            return
        for nome, percorso, categoria in risultati:
            self._card(nome, percorso, categoria)

    def _card(self, nome: str, percorso: str, categoria: str) -> None:
        card = ctk.CTkFrame(self.risultati_frame)
        card.pack(fill="x", pady=4, padx=4)
        card.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(card, text=categoria or "—",
                     font=ctk.CTkFont(size=10, weight="bold"),
                     text_color="gray", anchor="w").grid(
            row=0, column=0, padx=12, pady=(8, 0), sticky="w")
        ctk.CTkLabel(card, text=nome,
                     font=ctk.CTkFont(size=14, weight="bold"),
                     anchor="w").grid(row=1, column=0, padx=12, sticky="w")
        ctk.CTkLabel(card, text=percorso, font=ctk.CTkFont(size=11),
                     text_color="gray", anchor="w", wraplength=460).grid(
            row=2, column=0, padx=12, sticky="w")
        ctk.CTkButton(card, text="Apri", width=80, height=28,
                      fg_color="gray30", hover_color="gray40",
                      command=lambda p=percorso: self._apri(p)).grid(
            row=1, column=1, rowspan=2, padx=12, pady=8)

    def _apri(self, percorso: str) -> None:
        err = ApritorFile.apri(percorso)
        if err:
            self._popup_errore(err)

    def _popup_errore(self, testo: str) -> None:
        p = ctk.CTkToplevel(self)
        p.title("Errore"); p.geometry("360x120"); p.grab_set()
        ctk.CTkLabel(p, text=testo, font=ctk.CTkFont(size=12),
                     wraplength=320).pack(pady=20, padx=20)
        ctk.CTkButton(p, text="OK", width=80, command=p.destroy).pack()


# ===========================================================================
# Tab INDICIZZA
# ===========================================================================
class TabIndicizza(ctk.CTkFrame):
    def __init__(self, parent, db: GestoreDatabase,
                 config: ConfigFiltro,
                 on_completata=None) -> None:
        super().__init__(parent, fg_color="transparent")
        self.db           = db
        self.config       = config   # riferimento vivo, aggiornato da TabConfigurazione
        self.on_completata = on_completata
        self._indexer      = None
        self._in_esecuzione = False
        self._costruisci_ui()

    def _costruisci_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)

        fo = ctk.CTkFrame(self)
        fo.grid(row=0, column=0, padx=16, pady=(16, 8), sticky="ew")
        fo.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(fo, text="Opzioni indicizzazione",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=0, column=0, columnspan=2, padx=14, pady=(10, 6), sticky="w")

        ctk.CTkLabel(fo, text="Modalità dry-run", anchor="w").grid(
            row=1, column=0, padx=14, pady=6, sticky="w")
        self.switch_dryrun = ctk.CTkSwitch(
            fo, text="(simula senza spostare file)", width=200)
        self.switch_dryrun.grid(row=1, column=1, padx=14, pady=6, sticky="w")

        ctk.CTkLabel(fo, text="API Key Anthropic", anchor="w").grid(
            row=2, column=0, padx=14, pady=6, sticky="w")
        self.entry_apikey = ctk.CTkEntry(
            fo, placeholder_text="Lascia vuoto se ANTHROPIC_API_KEY è già impostata",
            show="*", width=340)
        self.entry_apikey.grid(row=2, column=1, padx=14, pady=6, sticky="ew")

        ctk.CTkLabel(fo, text="Categorie (opzionale)", anchor="w").grid(
            row=3, column=0, padx=14, pady=6, sticky="nw")
        self.entry_categorie = ctk.CTkEntry(
            fo,
            placeholder_text="Es: Lavoro, Fatture, Personale, Altro  (virgola come separatore)",
            width=340)
        self.entry_categorie.grid(row=3, column=1, padx=14, pady=(6, 14), sticky="ew")

        # Pulsanti
        fb = ctk.CTkFrame(self, fg_color="transparent")
        fb.grid(row=1, column=0, padx=16, pady=(0, 8), sticky="ew")

        self.btn_avvia = ctk.CTkButton(
            fb, text="▶  Avvia Indicizzazione",
            height=42, font=ctk.CTkFont(size=14, weight="bold"),
            command=self._avvia)
        self.btn_avvia.pack(side="left", padx=(0, 10))

        self.btn_rollback = ctk.CTkButton(
            fb, text="↩  Annulla ultimo", height=42,
            fg_color="gray30", hover_color="gray40",
            command=self._rollback, state="disabled")
        self.btn_rollback.pack(side="left")

        # Progress bar
        fp = ctk.CTkFrame(self, fg_color="transparent")
        fp.grid(row=2, column=0, padx=16, pady=(0, 8), sticky="ew")
        fp.grid_columnconfigure(0, weight=1)

        self.progress_bar = ctk.CTkProgressBar(fp, height=14)
        self.progress_bar.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.progress_bar.set(0)

        self.lbl_progress = ctk.CTkLabel(
            fp, text="", font=ctk.CTkFont(size=11), width=60, anchor="e")
        self.lbl_progress.grid(row=0, column=1)

        # Log
        self.log_frame = ctk.CTkScrollableFrame(self, label_text="Log operazioni")
        self.log_frame.grid(row=3, column=0, padx=16, pady=(0, 16), sticky="nsew")
        self.log_frame.grid_columnconfigure(0, weight=1)

    def _leggi_categorie(self) -> list[str] | None:
        testo = self.entry_categorie.get().strip()
        if not testo:
            return None
        return [c.strip() for c in testo.split(",") if c.strip()]

    def _avvia(self) -> None:
        if self._in_esecuzione:
            return
        try:
            from desktop_indexer_ai import DesktopIndexerAI
        except ImportError as e:
            self._log(f"Errore import: {e}", "red")
            return

        api_key  = self.entry_apikey.get().strip() or None
        dry_run  = self.switch_dryrun.get() == 1
        categorie = self._leggi_categorie()

        try:
            self._indexer = DesktopIndexerAI(
                categorie=categorie,
                dry_run=dry_run,
                api_key=api_key,
                db_path=self.db.db_path,
                config=self.config,                  # ← passa la config con i filtri
                on_progresso=self._callback_progresso,
            )
        except Exception as e:
            self._log(f"Impossibile inizializzare l'indexer: {e}", "red")
            return

        # Mostra nel log quali filtri sono attivi
        if self.config.filtro_attivo:
            kw = self.config.parola_chiave or "(nessuna)"
            cs = "sì" if self.config.case_sensitive else "no"
            self._log(f"🔎 Filtro attivo — parola chiave: «{kw}»  |  case-sensitive: {cs}",
                      "#4a9eff")
        else:
            self._log("🖥 Filtro disattivo — scansione dell'intero Desktop.", "gray")

        self._in_esecuzione = True
        self.progress_bar.set(0)
        self.lbl_progress.configure(text="")
        self.btn_avvia.configure(state="disabled", text="⏳  In corso…")
        self.btn_rollback.configure(state="disabled")
        threading.Thread(target=self._thread_indicizza, daemon=True).start()

    def _thread_indicizza(self) -> None:
        try:
            n = self._indexer.organizza()
            self.after(0, self._al_termine, n)
        except Exception as e:
            self.after(0, self._log, f"Errore: {e}", "red")
            self.after(0, self._ripristina_ui)

    def _callback_progresso(self, corrente: int, totale: int,
                             nome: str, categoria: str) -> None:
        pct = corrente / totale if totale > 0 else 0
        self.after(0, self.progress_bar.set, pct)
        self.after(0, self.lbl_progress.configure, {"text": f"{int(pct * 100)}%"})
        self.after(0, self._log, f"({corrente}/{totale})  {nome}  →  {categoria}")

    def _al_termine(self, n: int) -> None:
        self.progress_bar.set(1)
        self.lbl_progress.configure(text="100%")
        self._log(f"✔ Completato — {n} file elaborati.", "green")
        self._ripristina_ui()
        if n > 0 and not self._indexer.dry_run:
            self.btn_rollback.configure(state="normal")
        if self.on_completata:
            self.on_completata()

    def _rollback(self) -> None:
        if not self._indexer:
            return
        self._log("Rollback in corso…", "gray")
        self.btn_rollback.configure(state="disabled")
        threading.Thread(target=self._thread_rollback, daemon=True).start()

    def _thread_rollback(self) -> None:
        try:
            n = self._indexer.rollback()
            self.after(0, self._log,
                       f"✔ Rollback completato — {n} file ripristinati.", "green")
        except Exception as e:
            self.after(0, self._log, f"Errore rollback: {e}", "red")
        finally:
            if self.on_completata:
                self.after(0, self.on_completata)

    def _ripristina_ui(self) -> None:
        self._in_esecuzione = False
        self.btn_avvia.configure(state="normal", text="▶  Avvia Indicizzazione")

    def _log(self, testo: str, colore: str = "white") -> None:
        ctk.CTkLabel(
            self.log_frame, text=testo,
            font=ctk.CTkFont(size=11, family="Courier"),
            text_color=colore, anchor="w", justify="left",
        ).pack(fill="x", padx=6, pady=1)


# ===========================================================================
# Tab VISUALIZZA
# ===========================================================================
class TabVisualizza(ctk.CTkFrame):
    ICONA_CARTELLA = "📁"
    ICONA_FILE     = "📄"
    ICONE_EXT: dict[str, str] = {
        ".pdf": "📕",
        ".docx": "📝", ".doc": "📝",
        ".xlsx": "📊", ".xls": "📊", ".csv": "📊",
        ".pptx": "📋", ".ppt": "📋",
        ".txt": "📃",
        ".jpg": "🖼", ".jpeg": "🖼", ".png": "🖼",
        ".gif": "🖼", ".svg": "🖼", ".webp": "🖼",
        ".mp4": "🎬", ".mkv": "🎬", ".avi": "🎬",
        ".mp3": "🎵", ".wav": "🎵", ".flac": "🎵",
        ".zip": "🗜", ".rar": "🗜", ".gz": "🗜",
        ".exe": "⚙", ".msi": "⚙",
        ".py": "🐍",
    }

    def __init__(self, parent, db: GestoreDatabase) -> None:
        super().__init__(parent, fg_color="transparent")
        self.db = db
        self._percorsi: dict[str, str] = {}
        self._costruisci_ui()
        self._applica_stile()

    def _costruisci_ui(self) -> None:
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        toolbar = ctk.CTkFrame(self, fg_color="transparent")
        toolbar.grid(row=0, column=0, padx=16, pady=(12, 6), sticky="ew")

        self.btn_aggiorna = ctk.CTkButton(
            toolbar, text="↻  Aggiorna", width=120, height=34,
            command=self.aggiorna)
        self.btn_aggiorna.pack(side="left", padx=(0, 10))

        ctk.CTkButton(toolbar, text="Espandi tutto", width=120, height=34,
                      fg_color="gray30", hover_color="gray40",
                      command=self._espandi_tutto).pack(side="left", padx=(0, 6))

        ctk.CTkButton(toolbar, text="Collassa tutto", width=120, height=34,
                      fg_color="gray30", hover_color="gray40",
                      command=self._collassa_tutto).pack(side="left")

        self.lbl_info = ctk.CTkLabel(
            toolbar, text="", font=ctk.CTkFont(size=11), text_color="gray")
        self.lbl_info.pack(side="right")

        tree_container = ctk.CTkFrame(self)
        tree_container.grid(row=1, column=0, padx=16, pady=(0, 16), sticky="nsew")
        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

        self.scroll_v = ttk.Scrollbar(tree_container, orient="vertical")
        self.scroll_v.grid(row=0, column=1, sticky="ns")
        self.scroll_h = ttk.Scrollbar(tree_container, orient="horizontal")
        self.scroll_h.grid(row=1, column=0, sticky="ew")

        self.tree = ttk.Treeview(
            tree_container,
            columns=("dimensione", "data_modifica"),
            show="tree headings",
            yscrollcommand=self.scroll_v.set,
            xscrollcommand=self.scroll_h.set,
            selectmode="browse",
        )
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.scroll_v.configure(command=self.tree.yview)
        self.scroll_h.configure(command=self.tree.xview)

        self.tree.heading("#0",            text="Nome",           anchor="w")
        self.tree.heading("dimensione",    text="Dimensione",     anchor="e")
        self.tree.heading("data_modifica", text="Data modifica",  anchor="w")
        self.tree.column("#0",             width=380, minwidth=200, stretch=True)
        self.tree.column("dimensione",     width=90,  minwidth=70,  anchor="e", stretch=False)
        self.tree.column("data_modifica",  width=160, minwidth=120, stretch=False)

        self.tree.bind("<Double-1>", self._on_doppio_click)

    def _applica_stile(self) -> None:
        mode = ctk.get_appearance_mode()
        if mode == "Dark":
            bg, fg        = "#2b2b2b", "#dce4ee"
            sel_bg, sel_fg = "#1f538d", "#ffffff"
            heading       = "#1e1e1e"
            row_even, row_odd = "#2b2b2b", "#323232"
            border        = "#555555"
        else:
            bg, fg        = "#f0f0f0", "#1a1a1a"
            sel_bg, sel_fg = "#4a90d9", "#ffffff"
            heading       = "#d0d0d0"
            row_even, row_odd = "#f0f0f0", "#e4e4e4"
            border        = "#aaaaaa"

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview",
                        background=bg, foreground=fg, fieldbackground=bg,
                        bordercolor=border, rowheight=26, font=("Segoe UI", 10))
        style.configure("Treeview.Heading",
                        background=heading, foreground=fg,
                        font=("Segoe UI", 10, "bold"), relief="flat")
        style.map("Treeview",
                  background=[("selected", sel_bg)],
                  foreground=[("selected", sel_fg)])
        self.tree.tag_configure("pari",     background=row_even)
        self.tree.tag_configure("dispari",  background=row_odd)
        self.tree.tag_configure("cartella", font=("Segoe UI", 10, "bold"), foreground=fg)

    def aggiorna(self) -> None:
        self.btn_aggiorna.configure(state="disabled", text="⏳ Caricamento…")
        threading.Thread(target=self._carica_thread, daemon=True).start()

    def _carica_thread(self) -> None:
        try:
            dati = self.db.albero()
            self.after(0, self._popola_albero, dati)
        except Exception as e:
            self.after(0, self.lbl_info.configure,
                       {"text": f"Errore: {e}", "text_color": "red"})
        finally:
            self.after(0, self.btn_aggiorna.configure,
                       {"state": "normal", "text": "↻  Aggiorna"})

    def _popola_albero(self, dati: dict) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        self._percorsi.clear()

        if not dati:
            self.tree.insert("", "end", text="  Nessun file indicizzato.", values=("", ""))
            self.lbl_info.configure(text="DB vuoto o non trovato.", text_color="gray")
            return

        totale = 0
        for categoria, files in sorted(dati.items()):
            n = len(files)
            totale += n
            iid_cat = self.tree.insert("", "end",
                text=f"  {self.ICONA_CARTELLA}  {categoria}   ({n} file)",
                values=("", ""), open=True, tags=("cartella",))
            for i, f in enumerate(files):
                icona = self.ICONE_EXT.get(f["estensione"].lower(), self.ICONA_FILE)
                dim   = self._fmt_dim(f["dimensione_bytes"])
                data  = f["data_modifica"][:19] if f["data_modifica"] != "—" else "—"
                tag   = "pari" if i % 2 == 0 else "dispari"
                iid   = self.tree.insert(iid_cat, "end",
                    text=f"    {icona}  {f['nome']}",
                    values=(dim, data), tags=(tag,))
                self._percorsi[iid] = f["percorso"]

        self.lbl_info.configure(
            text=f"{len(dati)} categorie · {totale} file", text_color="gray")

    def _on_doppio_click(self, event) -> None:
        iid = self.tree.focus()
        if not iid:
            return
        if iid in self._percorsi:
            err = ApritorFile.apri(self._percorsi[iid])
            if err:
                p = ctk.CTkToplevel(self)
                p.title("Errore"); p.geometry("360x120"); p.grab_set()
                ctk.CTkLabel(p, text=err, font=ctk.CTkFont(size=12),
                             wraplength=320).pack(pady=20, padx=20)
                ctk.CTkButton(p, text="OK", width=80, command=p.destroy).pack()
        else:
            self.tree.item(iid, open=not self.tree.item(iid, "open"))

    def _espandi_tutto(self) -> None:
        for item in self.tree.get_children():
            self.tree.item(item, open=True)

    def _collassa_tutto(self) -> None:
        for item in self.tree.get_children():
            self.tree.item(item, open=False)

    @staticmethod
    def _fmt_dim(b: int) -> str:
        if b < 1024:     return f"{b} B"
        if b < 1024**2:  return f"{b/1024:.1f} KB"
        if b < 1024**3:  return f"{b/1024**2:.1f} MB"
        return f"{b/1024**3:.2f} GB"


# ===========================================================================
# Tab CONFIGURAZIONE
# ===========================================================================
class TabConfigurazione(ctk.CTkFrame):
    """
    Pannello per configurare i filtri di indicizzazione.

    Permette di:
      - Attivare/disattivare il filtro (se disattivo, indicizza tutto il Desktop)
      - Inserire una parola chiave da cercare nel nome della cartella
      - Scegliere se il match è case-sensitive tramite flag dedicato
      - Aggiungere/rimuovere cartelle da escludere sempre (con supporto wildcard)
      - Aggiungere/rimuovere estensioni da ignorare

    La configurazione viene salvata su config.json al click di "Salva".
    """

    def __init__(self, parent, config: ConfigFiltro) -> None:
        super().__init__(parent, fg_color="transparent")
        self.config = config
        self._costruisci_ui()
        self._carica_in_ui()

    # ------------------------------------------------------------------
    # Costruzione UI
    # ------------------------------------------------------------------

    def _costruisci_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # ---- Sezione 1: filtro generale ----
        frame_gen = ctk.CTkFrame(self)
        frame_gen.grid(row=0, column=0, padx=16, pady=(16, 8), sticky="ew")
        frame_gen.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(frame_gen, text="Filtro indicizzazione",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(
            row=0, column=0, columnspan=3, padx=14, pady=(10, 8), sticky="w")

        # Toggle attiva/disattiva
        ctk.CTkLabel(frame_gen, text="Abilita filtro", anchor="w").grid(
            row=1, column=0, padx=14, pady=(0, 8), sticky="w")

        switch_row = ctk.CTkFrame(frame_gen, fg_color="transparent")
        switch_row.grid(row=1, column=1, columnspan=2, padx=(0, 14),
                        pady=(0, 8), sticky="w")

        self.switch_filtro = ctk.CTkSwitch(
            switch_row, text="", width=50,
            command=self._aggiorna_stato_filtro)
        self.switch_filtro.pack(side="left", padx=(0, 10))

        self.lbl_stato = ctk.CTkLabel(
            switch_row,
            text="Disattivato — verrà indicizzato tutto il Desktop",
            font=ctk.CTkFont(size=11), text_color="gray")
        self.lbl_stato.pack(side="left")

        # Parola chiave + flag case-sensitive sulla stessa riga
        ctk.CTkLabel(frame_gen, text="Parola chiave", anchor="w").grid(
            row=2, column=0, padx=14, pady=(0, 6), sticky="w")

        kw_row = ctk.CTkFrame(frame_gen, fg_color="transparent")
        kw_row.grid(row=2, column=1, columnspan=2, padx=(0, 14),
                    pady=(0, 6), sticky="ew")
        kw_row.grid_columnconfigure(0, weight=1)

        self.entry_keyword = ctk.CTkEntry(
            kw_row,
            placeholder_text="Scrivi la parola chiave da cercare nei nomi delle cartelle…",
            height=36)
        self.entry_keyword.grid(row=0, column=0, sticky="ew", padx=(0, 12))

        # Flag case-sensitive come CTkSwitch con etichetta chiara
        case_frame = ctk.CTkFrame(kw_row, fg_color="transparent")
        case_frame.grid(row=0, column=1)

        self.switch_case = ctk.CTkSwitch(case_frame, text="", width=50)
        self.switch_case.pack(side="left", padx=(0, 6))

        ctk.CTkLabel(case_frame, text="Case\nsensitive",
                     font=ctk.CTkFont(size=11), justify="center").pack(side="left")

        # Nota esplicativa
        ctk.CTkLabel(
            frame_gen,
            text=(
                "ℹ  La parola chiave viene cercata nel nome di ogni cartella del Desktop.\n"
                "   Con «Case sensitive» attivo: «Report» ≠ «report».\n"
                "   Con «Case sensitive» disattivo: «report» trova anche «Report», «REPORT»."
            ),
            font=ctk.CTkFont(size=11), text_color="gray",
            anchor="w", justify="left",
        ).grid(row=3, column=0, columnspan=3, padx=14, pady=(2, 12), sticky="w")

        # ---- Sezione 2: liste cartelle escluse + estensioni ignorate ----
        frame_liste = ctk.CTkFrame(self)
        frame_liste.grid(row=1, column=0, padx=16, pady=(0, 8), sticky="nsew")
        frame_liste.grid_columnconfigure(0, weight=1)
        frame_liste.grid_columnconfigure(1, weight=1)
        frame_liste.grid_rowconfigure(0, weight=1)

        self._frame_escluse, self.list_escluse = self._crea_lista(
            frame_liste,
            titolo="Cartelle sempre escluse",
            placeholder="Es: Immagini_Personali  (supporta wildcard: Steam*)",
            col=0,
        )

        self._frame_ext, self.list_ext = self._crea_lista(
            frame_liste,
            titolo="Estensioni ignorate",
            placeholder="Es: .lnk  oppure  .tmp",
            col=1,
        )

        # ---- Pulsante Salva ----
        frame_btn = ctk.CTkFrame(self, fg_color="transparent")
        frame_btn.grid(row=2, column=0, padx=16, pady=(4, 16), sticky="ew")

        self.btn_salva = ctk.CTkButton(
            frame_btn, text="💾  Salva configurazione",
            height=40, font=ctk.CTkFont(size=13, weight="bold"),
            command=self._salva)
        self.btn_salva.pack(side="left", padx=(0, 12))

        self.lbl_feedback = ctk.CTkLabel(
            frame_btn, text="", font=ctk.CTkFont(size=12), text_color="green")
        self.lbl_feedback.pack(side="left")

    # ------------------------------------------------------------------
    # Widget lista generica (riusabile per cartelle escluse e estensioni)
    # ------------------------------------------------------------------

    def _crea_lista(self, parent, titolo: str, placeholder: str,
                    col: int) -> tuple:
        """
        Crea un pannello con:
          - Titolo
          - Campo input + pulsante ＋ (aggiunge alla lista)
          - Lista scrollabile con selezione click
          - Pulsante ✕ Rimuovi selezionato
        Restituisce (frame, lista_widget).
        """
        frame = ctk.CTkFrame(parent)
        frame.grid(row=0, column=col, padx=8, pady=10, sticky="nsew")
        frame.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(frame, text=titolo,
                     font=ctk.CTkFont(size=12, weight="bold")).grid(
            row=0, column=0, columnspan=2, padx=10, pady=(10, 6), sticky="w")

        entry = ctk.CTkEntry(frame, placeholder_text=placeholder, height=32)
        entry.grid(row=1, column=0, padx=10, pady=(0, 6), sticky="ew")

        btn_add = ctk.CTkButton(frame, text="＋", width=36, height=32,
                                command=lambda: self._aggiungi(entry, lista))
        btn_add.grid(row=1, column=1, padx=(4, 10), pady=(0, 6))
        entry.bind("<Return>", lambda _: self._aggiungi(entry, lista))

        lista = ctk.CTkScrollableFrame(frame, height=140)
        lista.grid(row=2, column=0, columnspan=2, padx=10, pady=(0, 6), sticky="nsew")
        lista.grid_columnconfigure(0, weight=1)
        lista._elementi:   list[str] = []
        lista._selezionato: str | None = None

        ctk.CTkButton(frame, text="✕  Rimuovi selezionato", height=28,
                      fg_color="gray30", hover_color="gray40",
                      command=lambda: self._rimuovi_selezionato(lista)).grid(
            row=3, column=0, columnspan=2, padx=10, pady=(0, 10), sticky="ew")

        return frame, lista

    # ------------------------------------------------------------------
    # Logica lista
    # ------------------------------------------------------------------

    def _aggiungi(self, entry: ctk.CTkEntry, lista) -> None:
        testo = entry.get().strip()
        if not testo or testo in lista._elementi:
            entry.delete(0, "end")
            return
        lista._elementi.append(testo)
        self._ridisegna_lista(lista)
        entry.delete(0, "end")

    def _rimuovi_selezionato(self, lista) -> None:
        if not lista._selezionato:
            return
        try:
            lista._elementi.remove(lista._selezionato)
            lista._selezionato = None
            self._ridisegna_lista(lista)
        except ValueError:
            pass

    def _ridisegna_lista(self, lista) -> None:
        for w in lista.winfo_children():
            w.destroy()
        lista._selezionato = None

        for elemento in lista._elementi:
            riga = ctk.CTkFrame(lista, fg_color="transparent")
            riga.pack(fill="x", pady=2)
            riga.grid_columnconfigure(0, weight=1)

            lbl = ctk.CTkLabel(riga, text=elemento, anchor="w",
                               font=ctk.CTkFont(size=12))
            lbl.grid(row=0, column=0, padx=6, sticky="w")

            def _on_click(e, el=elemento, r=riga, lst=lista):
                lst._selezionato = el
                for child in lst.winfo_children():
                    child.configure(fg_color="transparent")
                r.configure(fg_color=("gray80", "gray25"))

            riga.bind("<Button-1>", _on_click)
            lbl.bind("<Button-1>", _on_click)

    # ------------------------------------------------------------------
    # Carica / Salva
    # ------------------------------------------------------------------

    def _carica_in_ui(self) -> None:
        """Popola i widget con i valori della config salvata."""
        if self.config.filtro_attivo:
            self.switch_filtro.select()
        else:
            self.switch_filtro.deselect()
        self._aggiorna_stato_filtro()

        self.entry_keyword.delete(0, "end")
        self.entry_keyword.insert(0, self.config.parola_chiave)

        if self.config.case_sensitive:
            self.switch_case.select()
        else:
            self.switch_case.deselect()

        self.list_escluse._elementi = list(self.config.cartelle_escluse)
        self._ridisegna_lista(self.list_escluse)

        self.list_ext._elementi = list(self.config.estensioni_escluse)
        self._ridisegna_lista(self.list_ext)

    def _salva(self) -> None:
        """Legge i widget, aggiorna la dataclass e la persiste su JSON."""
        self.config.filtro_attivo     = self.switch_filtro.get() == 1
        self.config.parola_chiave     = self.entry_keyword.get().strip()
        self.config.case_sensitive    = self.switch_case.get() == 1
        self.config.cartelle_escluse  = list(self.list_escluse._elementi)
        self.config.estensioni_escluse = list(self.list_ext._elementi)
        self.config.salva()

        self.lbl_feedback.configure(text="✔ Configurazione salvata", text_color="green")
        self.after(2500, lambda: self.lbl_feedback.configure(text=""))

    def _aggiorna_stato_filtro(self) -> None:
        if self.switch_filtro.get() == 1:
            self.lbl_stato.configure(
                text="Attivato — verranno indicizzate solo le cartelle corrispondenti",
                text_color="#4a9eff")
        else:
            self.lbl_stato.configure(
                text="Disattivato — verrà indicizzato tutto il Desktop",
                text_color="gray")


# ===========================================================================
# Finestra principale
# ===========================================================================
class FileFinder(ctk.CTk):
    """App unificata: Cerca · Indicizza · Visualizza · Configurazione."""

    def __init__(self) -> None:
        super().__init__()
        self.db     = GestoreDatabase()
        self.config = ConfigFiltro.carica()
        self.db.inizializza()
        self._costruisci_ui()
        self._aggiorna_statistiche()
        if self.db.db_path.exists():
            self.tab_visualizza.aggiorna()

    def _costruisci_ui(self) -> None:
        self.title("File Finder — Archivio Desktop")
        self.geometry("880x700")
        self.minsize(680, 540)
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, padx=20, pady=(18, 0), sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(header, text="File Finder",
                     font=ctk.CTkFont(size=26, weight="bold"), anchor="w").grid(
            row=0, column=0, sticky="w")

        self.lbl_stats = ctk.CTkLabel(
            header, text="", font=ctk.CTkFont(size=11),
            text_color="gray", anchor="w")
        self.lbl_stats.grid(row=1, column=0, sticky="w")

        self.tabview = ctk.CTkTabview(self)
        self.tabview.grid(row=1, column=0, padx=16, pady=(10, 16), sticky="nsew")

        for tab in ("🔍  Cerca", "🗂  Indicizza", "🌳  Visualizza", "⚙  Configurazione"):
            self.tabview.add(tab)

        self.tab_cerca = TabCerca(self.tabview.tab("🔍  Cerca"), self.db)
        self.tab_cerca.pack(fill="both", expand=True)

        self.tab_indicizza = TabIndicizza(
            self.tabview.tab("🗂  Indicizza"), self.db,
            config=self.config,
            on_completata=self._dopo_indicizzazione)
        self.tab_indicizza.pack(fill="both", expand=True)

        self.tab_visualizza = TabVisualizza(
            self.tabview.tab("🌳  Visualizza"), self.db)
        self.tab_visualizza.pack(fill="both", expand=True)

        self.tab_configurazione = TabConfigurazione(
            self.tabview.tab("⚙  Configurazione"), self.config)
        self.tab_configurazione.pack(fill="both", expand=True)

    def _aggiorna_statistiche(self) -> None:
        s = self.db.statistiche()
        filtro_txt = "  ·  🔎 Filtro attivo" if self.config.filtro_attivo else ""
        self.lbl_stats.configure(
            text=(f"{s['totale']} file indicizzati · {s['categorie']} categorie · "
                  f"Aggiornato: {s['ultimo_aggiornamento']}{filtro_txt}"))

    def _dopo_indicizzazione(self) -> None:
        self._aggiorna_statistiche()
        self.tab_cerca.aggiorna_dopo_indicizzazione()
        self.tab_visualizza.aggiorna()


# ===========================================================================
# Avvio
# ===========================================================================
if __name__ == "__main__":
    app = FileFinder()
    app.mainloop()
