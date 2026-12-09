"""
desktop_indexer_ai.py

Organizza il Desktop analizzando nome e contenuto dei file tramite Claude AI,
e salva i risultati nel database SQLite condiviso con file_finder.py.

Richiede: pip install anthropic pdfplumber python-docx openpyxl

Variabile d'ambiente necessaria:
    ANTHROPIC_API_KEY=sk-...
"""

import os
import sqlite3
import shutil
import logging
from pathlib import Path
from datetime import datetime
from typing import Callable

import anthropic

from file_finder import GestoreDatabase, DB_PATH, ConfigFiltro

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)


# ===========================================================================
# Classe: estrae testo grezzo da vari formati
# ===========================================================================
class EstrattoTesto:
    """Estrae testo leggibile da file di vario formato."""

    MAX_CHARS = 1500

    def estrai(self, path: Path) -> str:
        ext = path.suffix.lower()
        testo = ""
        try:
            if ext == ".txt":
                testo = self._da_txt(path)
            elif ext == ".pdf":
                testo = self._da_pdf(path)
            elif ext == ".docx":
                testo = self._da_docx(path)
            elif ext in (".xlsx", ".csv"):
                testo = self._da_tabella(path, ext)
        except Exception as e:
            logger.warning("Estrazione testo fallita per '%s': %s", path.name, e)
        return testo[: self.MAX_CHARS]

    def _da_txt(self, path: Path) -> str:
        return path.read_text(encoding="utf-8", errors="ignore")

    def _da_pdf(self, path: Path) -> str:
        try:
            import pdfplumber
        except ImportError:
            logger.warning("pdfplumber non installato. pip install pdfplumber")
            return ""
        testo = []
        with pdfplumber.open(path) as pdf:
            for pagina in pdf.pages[:3]:
                t = pagina.extract_text()
                if t:
                    testo.append(t)
        return "\n".join(testo)

    def _da_docx(self, path: Path) -> str:
        try:
            from docx import Document
        except ImportError:
            logger.warning("python-docx non installato. pip install python-docx")
            return ""
        doc = Document(str(path))
        return "\n".join(p.text for p in doc.paragraphs if p.text.strip())

    def _da_tabella(self, path: Path, ext: str) -> str:
        if ext == ".csv":
            return path.read_text(encoding="utf-8", errors="ignore")
        try:
            import openpyxl
        except ImportError:
            logger.warning("openpyxl non installato. pip install openpyxl")
            return ""
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        righe = []
        ws = wb.active
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i >= 20:
                break
            righe.append("\t".join(str(c) for c in row if c is not None))
        return "\n".join(righe)


# ===========================================================================
# Classe: classifica un file tramite Claude
# ===========================================================================
class ClassificatoreAI:
    """Usa Claude per classificare un file in una categoria."""

    MODELLO = "claude-sonnet-4-20250514"

    CATEGORIE_DEFAULT = [
        "Documenti_Lavoro",
        "Documenti_Personali",
        "Fatture_e_Contabilita",
        "CV_e_Candidature",
        "Immagini",
        "Screenshot",
        "Video_e_Audio",
        "Codice_e_Sviluppo",
        "Setup_e_Archivi",
        "Altro",
    ]

    def __init__(
        self,
        categorie: list[str] | None = None,
        api_key: str | None = None,
    ) -> None:
        self.categorie = categorie if categorie is not None else self.CATEGORIE_DEFAULT
        self.client = anthropic.Anthropic(
            api_key=api_key or os.environ.get("ANTHROPIC_API_KEY")
        )

    def classifica(self, nome_file: str, testo_estratto: str = "") -> str:
        categorie_str = "\n".join(f"- {c}" for c in self.categorie)
        sezione_contenuto = (
            f"\nEstratto del contenuto:\n{testo_estratto}"
            if testo_estratto.strip()
            else "\n(Contenuto non disponibile o non estraibile)"
        )
        prompt = f"""Sei un assistente che organizza file su un computer.
Devi classificare il file seguente in UNA SOLA delle categorie elencate.

Nome file: {nome_file}{sezione_contenuto}

Categorie disponibili:
{categorie_str}

Rispondi SOLO con il nome esatto della categoria, senza spiegazioni, senza punteggiatura."""

        risposta = self.client.messages.create(
            model=self.MODELLO,
            max_tokens=50,
            messages=[{"role": "user", "content": prompt}],
        )
        categoria_scelta = risposta.content[0].text.strip()
        if categoria_scelta not in self.categorie:
            logger.warning(
                "Categoria non valida dall'AI ('%s'), uso 'Altro'.", categoria_scelta)
            return "Altro"
        return categoria_scelta


# ===========================================================================
# Classe principale
# ===========================================================================
class DesktopIndexerAI:
    """
    Organizza il Desktop con AI, applica i filtri della ConfigFiltro e
    salva i metadati nel database SQLite condiviso con file_finder.py.

    Il parametro `config` è opzionale: se None il comportamento è identico
    alla versione senza filtri (retrocompatibile).
    """

    IGNORA_DEFAULT: set[str] = {".py", ".sh", ".bat", ".lnk"}

    def __init__(
        self,
        categorie: list[str] | None = None,
        estensioni_da_ignorare: set[str] | None = None,
        dry_run: bool = False,
        api_key: str | None = None,
        db_path: Path = DB_PATH,
        config: ConfigFiltro | None = None,
        on_progresso: Callable[[int, int, str, str], None] | None = None,
    ) -> None:
        """
        Args:
            categorie: Categorie AI. Se None usa CATEGORIE_DEFAULT.
            estensioni_da_ignorare: Override delle estensioni da saltare.
                                    Se None legge dalla config (o usa IGNORA_DEFAULT).
            dry_run: Se True simula senza spostare nulla.
            api_key: Chiave API Anthropic (fallback su variabile d'ambiente).
            db_path: Percorso del database SQLite condiviso.
            config: ConfigFiltro caricata dalla GUI. Se None nessun filtro attivo.
            on_progresso: Callback (corrente, totale, nome_file, categoria)
                          chiamata per ogni file elaborato.
        """
        self.desktop_path = Path.home() / "Desktop"
        self.dry_run      = dry_run
        self.on_progresso = on_progresso
        self.config       = config or ConfigFiltro()   # default = nessun filtro

        # Le estensioni da ignorare vengono dalla config se non override esplicito
        if estensioni_da_ignorare is not None:
            self.estensioni_da_ignorare = estensioni_da_ignorare
        else:
            ext_config = set(self.config.estensioni_escluse)
            self.estensioni_da_ignorare = ext_config if ext_config else self.IGNORA_DEFAULT

        self._estrattore    = EstrattoTesto()
        self._classificatore = ClassificatoreAI(categorie=categorie, api_key=api_key)
        self._db            = GestoreDatabase(db_path)
        self._db.inizializza()

        self._log_spostamenti: list[dict[str, Path]] = []

    # ------------------------------------------------------------------
    # Metodi privati
    # ------------------------------------------------------------------

    def _verifica_desktop(self) -> None:
        if not self.desktop_path.exists():
            raise FileNotFoundError(
                f"Desktop non trovato: '{self.desktop_path}'. "
                "Imposta 'indexer.desktop_path' con il percorso corretto."
            )

    def _deve_ignorare(self, elemento: Path) -> bool:
        """
        Decide se saltare un elemento del Desktop.

        Ordine di valutazione:
        1. File nascosti (iniziano con ".")
        2. Estensioni da ignorare (dalla config o IGNORA_DEFAULT)
        3. Cartelle: applica il filtro parola chiave (se filtro attivo)
        4. File diretti sul Desktop (non in sottocartelle): sempre inclusi
           se il filtro è disattivo; esclusi se filtro attivo e
           la parola chiave non matcha il nome del file stesso
        """
        # File nascosti sempre ignorati
        if elemento.name.startswith("."):
            return True

        # Estensioni ignorate (vale per file, non per cartelle)
        if elemento.is_file() and elemento.suffix.lower() in self.estensioni_da_ignorare:
            return True

        # Cartelle: applica il filtro parola chiave
        if elemento.is_dir():
            inclusa = self.config.cartella_inclusa(elemento.name)
            if not inclusa:
                logger.debug("Cartella esclusa dal filtro: '%s'", elemento.name)
            return not inclusa

        # File diretti sul Desktop (non dentro una sottocartella gestita)
        # Se il filtro è attivo, i file diretti sul Desktop vengono saltati:
        # l'indicizzatore lavora sulle cartelle filtrate, non sui file sparsi.
        if self.config.filtro_attivo:
            return True

        return False

    def _ottieni_nome_univoco(self, cartella_dest: Path, file_name: str) -> Path:
        dest = cartella_dest / file_name
        if not dest.exists():
            return dest
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return cartella_dest / f"{dest.stem}_{timestamp}{dest.suffix}"

    def _salva_su_db(self, elemento: Path, path_finale: Path,
                     categoria: str, testo: str) -> None:
        """Inserisce o aggiorna il record del file nel database."""
        try:
            stat = elemento.stat()
            with sqlite3.connect(self._db.db_path) as conn:
                conn.execute("""
                    INSERT INTO file_indicizzati
                        (nome_file, percorso, categoria, estensione,
                         dimensione_bytes, data_modifica, contenuto_testo)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(percorso) DO UPDATE SET
                        nome_file           = excluded.nome_file,
                        categoria           = excluded.categoria,
                        estensione          = excluded.estensione,
                        dimensione_bytes    = excluded.dimensione_bytes,
                        data_modifica       = excluded.data_modifica,
                        contenuto_testo     = excluded.contenuto_testo,
                        data_indicizzazione = datetime('now')
                """, (
                    path_finale.name, str(path_finale), categoria,
                    elemento.suffix.lower(), stat.st_size,
                    datetime.fromtimestamp(stat.st_mtime).isoformat(), testo,
                ))
                conn.execute(
                    "INSERT INTO log_spostamenti (percorso_da, percorso_a) VALUES (?, ?)",
                    (str(elemento), str(path_finale))
                )
                conn.commit()
        except Exception as e:
            logger.error("Errore salvataggio DB per '%s': %s", elemento.name, e)

    def _elementi_da_scansionare(self) -> list[Path]:
        """
        Restituisce la lista degli elementi da elaborare.

        - Filtro disattivo: tutti i file diretti sul Desktop
        - Filtro attivo: tutti i file dentro le cartelle che passano
          il filtro parola chiave (ricorsivo un livello)
        """
        if not self.config.filtro_attivo:
            # Comportamento originale: file diretti sul Desktop
            return [
                e for e in self.desktop_path.iterdir()
                if not self._deve_ignorare(e) and e.is_file()
            ]

        # Filtro attivo: scansiona il contenuto delle cartelle filtrate
        elementi = []
        for cartella in sorted(self.desktop_path.iterdir()):
            if not cartella.is_dir():
                continue
            if not self.config.cartella_inclusa(cartella.name):
                logger.info("Cartella esclusa: '%s'", cartella.name)
                continue
            logger.info("Cartella inclusa: '%s'", cartella.name)
            for file in sorted(cartella.iterdir()):
                if file.is_file() and not file.name.startswith("."):
                    if file.suffix.lower() not in self.estensioni_da_ignorare:
                        elementi.append(file)
        return elementi

    # ------------------------------------------------------------------
    # API pubblica
    # ------------------------------------------------------------------

    def organizza(self) -> int:
        """
        Avvia la scansione AI e salva i risultati nel DB.

        Returns:
            Numero di file spostati (o simulati in dry_run).
        """
        self._verifica_desktop()

        prefisso = "[DRY-RUN] " if self.dry_run else ""
        logger.info("%sDesktopIndexerAI avviato su: %s", prefisso, self.desktop_path)

        if self.config.filtro_attivo:
            kw = self.config.parola_chiave or "(nessuna)"
            cs = "sì" if self.config.case_sensitive else "no"
            logger.info("Filtro attivo — parola chiave: «%s» | case-sensitive: %s", kw, cs)
        else:
            logger.info("Filtro disattivo — scansione dell'intero Desktop.")

        self._log_spostamenti.clear()
        contatore_spostati = 0
        contatore_errori   = 0

        elementi = self._elementi_da_scansionare()
        totale   = len(elementi)
        logger.info("Elementi da elaborare: %d", totale)

        for i, elemento in enumerate(elementi, start=1):
            logger.info("(%d/%d) Analisi: '%s'", i, totale, elemento.name)

            testo = self._estrattore.estrai(elemento)

            try:
                categoria = self._classificatore.classifica(elemento.name, testo)
            except anthropic.APIError as e:
                logger.error("Errore API per '%s': %s — saltato.", elemento.name, e)
                contatore_errori += 1
                continue

            cartella_dest = self.desktop_path / categoria

            try:
                if not self.dry_run:
                    cartella_dest.mkdir(exist_ok=True)
                    path_finale = self._ottieni_nome_univoco(cartella_dest, elemento.name)
                    shutil.move(str(elemento), str(path_finale))
                    self._salva_su_db(elemento, path_finale, categoria, testo)
                else:
                    path_finale = self._ottieni_nome_univoco(cartella_dest, elemento.name)

                self._log_spostamenti.append({"da": elemento, "a": path_finale})
                logger.info("%s'%s'  ->  %s/", prefisso, elemento.name, categoria)
                contatore_spostati += 1

                if self.on_progresso:
                    self.on_progresso(i, totale, elemento.name, categoria)

            except (PermissionError, OSError) as e:
                logger.error("Impossibile spostare '%s': %s", elemento.name, e)
                contatore_errori += 1

        logger.info("%sCompletato. Spostati: %d | Errori: %d",
                    prefisso, contatore_spostati, contatore_errori)
        return contatore_spostati

    def rollback(self) -> int:
        """
        Annulla l'ultimo organizza() e aggiorna i percorsi nel database.

        Returns:
            Numero di file ripristinati con successo.
        """
        if not self._log_spostamenti:
            logger.warning("Nessuno spostamento da annullare.")
            return 0

        ripristinati = 0
        for op in reversed(self._log_spostamenti):
            try:
                shutil.move(str(op["a"]), str(op["da"]))
                with sqlite3.connect(self._db.db_path) as conn:
                    conn.execute(
                        "UPDATE file_indicizzati SET percorso=?, nome_file=? WHERE percorso=?",
                        (str(op["da"]), op["da"].name, str(op["a"]))
                    )
                    conn.commit()
                logger.info("Ripristinato: '%s'", op["da"].name)
                ripristinati += 1
            except (PermissionError, OSError) as e:
                logger.error("Impossibile ripristinare '%s': %s", op["a"].name, e)

        self._log_spostamenti.clear()
        logger.info("Rollback completato. File ripristinati: %d", ripristinati)
        return ripristinati
