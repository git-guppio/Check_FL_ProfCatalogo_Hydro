import sys
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QPushButton, QLabel, QTextEdit, 
                             QFileDialog, QGroupBox, QSplitter)
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont, QTextCursor, QColor
from datetime import datetime
import os
import pandas as pd
import SAP_Connection
import SAP_Transactions
import DF_Tools
import re

class SAPVerifierGUI(QMainWindow):
    def __init__(self):
        super().__init__()
        self.df_utils = DF_Tools.DataFrameTools()
        self.file_path = None
        self.df = None  # DataFrame per memorizzare i dati CSV
        self.init_ui()
        
    def init_ui(self):
        self.setWindowTitle("Verificatore Codici SAP")
        self.setGeometry(100, 100, 900, 600)
        
        # Widget centrale
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        # Layout principale orizzontale
        main_layout = QHBoxLayout()
        central_widget.setLayout(main_layout)
        
        # Splitter per dividere le due sezioni
        splitter = QSplitter(Qt.Horizontal)
        main_layout.addWidget(splitter)
        
        # ===== SEZIONE SINISTRA =====
        left_group = QGroupBox("Controlli")
        left_layout = QVBoxLayout()
        left_group.setLayout(left_layout)
        
        # Bottone selezione file
        self.select_btn = QPushButton("Seleziona File CSV")
        self.select_btn.setMinimumHeight(40)
        self.select_btn.clicked.connect(self.select_file)
        left_layout.addWidget(self.select_btn)
        
        # Label per nome file
        self.file_label = QLabel("Nessun file selezionato")
        self.file_label.setWordWrap(True)
        self.file_label.setStyleSheet("color: gray; padding: 10px;")
        left_layout.addWidget(self.file_label)
        
        # Spazio
        left_layout.addSpacing(20)
        
        # Bottone verifica
        self.verify_btn = QPushButton("Avvia Verifica Codici SAP")
        self.verify_btn.setMinimumHeight(40)
        self.verify_btn.setEnabled(False)
        self.verify_btn.clicked.connect(self.start_verification)
        left_layout.addWidget(self.verify_btn)
        
        # Stretch per spingere tutto in alto
        left_layout.addStretch()
        
        # Imposta larghezza minima e massima
        left_group.setMinimumWidth(250)
        left_group.setMaximumWidth(350)
        
        # ===== SEZIONE DESTRA =====
        right_group = QGroupBox("Log di Esecuzione")
        right_layout = QVBoxLayout()
        right_group.setLayout(right_layout)
        
        # Area di testo per il log
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.setFont(QFont("Consolas", 9))
        right_layout.addWidget(self.log_text)
        
        # Aggiungi le sezioni allo splitter
        splitter.addWidget(left_group)
        splitter.addWidget(right_group)
        
        # Imposta proporzioni iniziali (30% sinistra, 70% destra)
        splitter.setSizes([300, 600])
        
        # Messaggio iniziale
        self.log_message("Applicazione avviata. Seleziona un file CSV per iniziare.", "info")
        
    def select_file(self):
        """Apre il dialog per la selezione del file CSV"""
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Seleziona file CSV",
            "",
            "File CSV (*.csv);;Tutti i file (*.*)"
        )
        
        if file_path:
            self.file_path = file_path
            file_name = os.path.basename(file_path)
            self.file_label.setText(f"File: {file_name}")
            self.file_label.setStyleSheet("color: black; padding: 10px;")
            self.verify_btn.setEnabled(True)
            self.log_message(f"File selezionato: {file_name}", "success")
            self.log_message(f"Percorso completo: {file_path}", "debug")
    
    def start_verification(self):
        """Avvia il processo di verifica dei codici SAP"""
        if not self.file_path:
            self.log_message("ERRORE: Nessun file selezionato!", "error")
            return
        
        # Disabilita i bottoni durante l'elaborazione
        self.verify_btn.setEnabled(False)
        self.select_btn.setEnabled(False)
        
        self.log_message("=" * 50, "info")
        self.log_message("Avvio verifica codici SAP...", "info")
        self.log_message("=" * 50, "info")
        
        # Carica il file CSV
        if not self.load_csv():
            self.verify_btn.setEnabled(True)
            self.select_btn.setEnabled(True)
            return
        
        # Processa le colonne FL
        if not self.process_fl_columns():
            self.verify_btn.setEnabled(True)
            self.select_btn.setEnabled(True)
            return
        
        # Salva il dataframe risultante in un file Excel
        output_file = os.path.splitext(self.file_path)[0] + "_modificato.xlsx"
        try:
            self.df.to_excel(output_file, index=False)
            self.log_message(f"Risultati salvati in: {output_file}", "success")
        except Exception as e:
            self.log_message(f"Errore nel salvataggio del file Excel: {str(e)}", "error")
            return
        
        # Qui implementerai la logica per estrazione dati aggiornati da SAP
        self.log_message("STEP 3: Estraggo tabella SAP ZPM4R_GL_T_FL...", "info")
        try:
            with SAP_Connection.SAPGuiConnection() as sap:
                if sap.is_connected():
                    session = sap.get_session()
                    if session:
                        self.log_message("Estrazione dati tabella ZPM4R_GL_T_FL", 'info')
                        extractor = SAP_Transactions.SAPDataExtractor(session)
                        string_ZPM4R_GL_T_FL = extractor.extract_ZPM4R_GL_T_FL("L")
                        # Pulisce i nomi delle colonne
                        df_ZPM4R_GL_T_FL = self.df_utils.clean_data(string_ZPM4R_GL_T_FL)
                        # Verifica che il DataFrame sia valido
                        if not(self.df_utils.check_dataframe(df_ZPM4R_GL_T_FL, name="ZPM4R_GL_T_FL")):
                            print("Errore nella verifica del DataFrame")
                            sys.exit(1)
                        else:
                            # Aggiunge la colonna per la verifica
                            df_ZPM4R_GL_T_FL = self.df_utils.add_concatenated_column_SAP(df_ZPM4R_GL_T_FL, "Valore Livello", "Valore Liv. Superiore", "Valore Liv. Superiore_1", "Liv.Sede")
                            # Stampa anteprima del dataframe
                            print("---- Stampa df: df_ZPM4R_GL_T_FL ----")                
                            print(df_ZPM4R_GL_T_FL)                         
                            self.log_message("Estrazione completata con successo", 'success')
                else:
                    self.log_message("Connessione SAP NON attiva", 'error')
                    return
        except Exception as e:
            self.log_message(f"Estrazione dati SAP: Errore: {str(e)}", 'error')
            return
        
        # Qui implementerai la logica di verifica nei prossimi passi
        self.log_message("STEP 4: Verifico Espressioni regolari...", "info")
        df_ZPM4R_GL_T_FL = self.verifica_espressioni_regolari(df_ZPM4R_GL_T_FL)

        # Salva il dataframe risultante in un file Excel
        # Estrae solo il percorso della directory dal file csv selezionato
        directory = os.path.dirname(self.file_path)

        # Crea il nuovo percorso completo con il nome fisso
        output_file = os.path.join(directory, "ZPM4R_GL_T_FL_verificato.xlsx")
        try:
            df_ZPM4R_GL_T_FL.to_excel(output_file, index=False)
            self.log_message(f"Risultati salvati in: {output_file}", "success")
        except Exception as e:
            self.log_message(f"Errore nel salvataggio del file Excel: {str(e)}", "error")
            return

        # Placeholder per la logica di verifica
        self.log_message("Verifica completata con successo", "success")
        
        # Placeholder per la logica di verifica
        self.log_message("Processo completato!", "success")
        
        # Riabilita i bottoni
        self.verify_btn.setEnabled(True)
        self.select_btn.setEnabled(True)

    def verifica_espressioni_regolari(self, df_ZPM4R_GL_T_FL):
        """
        Verifica le stringhe contro un insieme di espressioni regolari raggruppate per lunghezza,
        con priorità ai pattern più specifici e rilevamento di ambiguità.
        
        FUNZIONAMENTO:
        --------------
        La funzione confronta ogni stringa in df_ZPM4R_GL_T_FL['conc_RE'] con le espressioni 
        regolari in self.df['conc_RE'], ottimizzando il processo attraverso:
        
        1. RAGGRUPPAMENTO PER LUNGHEZZA:
        - Confronta solo stringhe e pattern con la stessa lunghezza (self.df['lunghezza'] 
            vs df_ZPM4R_GL_T_FL['Liv.Sede'])
        - Riduce drasticamente il numero di confronti necessari
        
        2. ORDINAMENTO PER SPECIFICITÀ:
        - Calcola la specificità di ogni pattern contando le occorrenze di '[A-Z0-9]'
        - Pattern con meno wildcard sono più specifici (es: "14_39[A-Z0-9]_U0_5" ha 
            specificità 1, mentre "14_39[A-Z0-9]_U[A-Z0-9]_5" ha specificità 2)
        - Ordina i pattern in ordine crescente di specificità (più specifici prima)
        
        3. MATCHING CON PRIORITÀ:
        - Testa i pattern dal più specifico al meno specifico
        - Al primo match, raccoglie SOLO i pattern con la stessa specificità
        - Si ferma quando incontra pattern con specificità diversa (maggiore)
        - Questo evita che pattern generici facciano match su stringhe che dovrebbero
            corrispondere a pattern più specifici
        
        4. RILEVAMENTO AMBIGUITÀ:
        - Se più pattern DELLA STESSA SPECIFICITÀ fanno match sulla stessa stringa,
            viene segnalato come errore (ERRORE_MULTIPLO)
        - Questo indica un problema nella configurazione dei pattern che necessita 
            correzione manuale
        - Se pattern di specificità diverse fanno match, viene usato solo il più specifico
        
        LOGICA DI VALUTAZIONE:
        ---------------------
        Per ogni stringa vengono prodotti tre possibili risultati:
        
        - result = True: 
            Esattamente UN pattern ha fatto match. La stringa è valida.
            valoreAtteso contiene il valore di Prof.Catalogo associato al pattern
        
        - result = 'ERRORE_MULTIPLO': 
            Più pattern della STESSA specificità hanno fatto match. Ambiguità nei dati.
            valoreAtteso contiene un messaggio descrittivo dell'errore
        
        - result = False: 
            Nessun pattern ha fatto match. La stringa non è riconosciuta.
            valoreAtteso rimane None
        
        ESEMPIO:
        --------
        Pattern ordinati per specificità (lunghezza 5):
            1. "14_391_U0_5"              (specificità 0 - pattern esatto)
            2. "14_39[A-Z0-9]_U0_5"       (specificità 1 - 1 wildcard)
            3. "14_39[A-Z0-9]_U[A-Z0-9]_5" (specificità 2 - 2 wildcard)
        
        Test stringa "14_391_U0_5":
            → Match con pattern #1 (spec. 0)
            → Non controlla #2 e #3 (specificità maggiore)
            → result = True, valoreAtteso = Prof.Catalogo del pattern #1
        
        Test stringa "14_392_U0_5":
            → No match con #1
            → Match con pattern #2 (spec. 1)
            → Non controlla #3 (specificità maggiore)
            → result = True, valoreAtteso = Prof.Catalogo del pattern #2
        
        Test stringa "14_393_UA_5":
            → No match con #1 e #2
            → Match con pattern #3 (spec. 2)
            → result = True, valoreAtteso = Prof.Catalogo del pattern #3
        
        Args:
            df_ZPM4R_GL_T_FL (pd.DataFrame): DataFrame contenente le stringhe da verificare.
                Deve contenere le colonne:
                - 'conc_RE': stringhe da verificare
                - 'Liv.Sede': lunghezza (usata per il raggruppamento)
        
        Returns:
            pd.DataFrame: Il DataFrame di input con due nuove colonne:
                - 'result': True | False | 'ERRORE_MULTIPLO'
                - 'valoreAtteso': valore di Prof.Catalogo o messaggio di errore
        
        Note:
            - self.df deve contenere le colonne: 'conc_RE', 'Prof.Catalogo', 'lunghezza'
            - I valori nulli nelle colonne 'Liv.Sede' e 'lunghezza' vengono ignorati
            - Pattern regex non validi vengono segnalati nel log ma non interrompono l'esecuzione
        """
        try:
            
            # Pulisci i dati
            self.df['lunghezza'] = pd.to_numeric(
                self.df['lunghezza'].astype(str).str.strip(), 
                errors='coerce'
            )
            
            df_ZPM4R_GL_T_FL['Liv.Sede'] = pd.to_numeric(
                df_ZPM4R_GL_T_FL['Liv.Sede'].astype(str).str.strip(), 
                errors='coerce'
            )
            
            # Inizializza le nuove colonne
            df_ZPM4R_GL_T_FL['result'] = None
            df_ZPM4R_GL_T_FL['valoreAtteso'] = None
            
            # Raggruppa le regex per lunghezza e ordina per specificità
            regex_per_lunghezza = {}
            for lungh in self.df['lunghezza'].unique():
                if pd.notna(lungh):
                    mask = self.df['lunghezza'] == lungh
                    df_temp = self.df[mask][['conc_RE', 'Prof.Catalogo']].dropna(subset=['conc_RE']).copy()
                    
                    # Calcola specificità
                    df_temp['specificita'] = df_temp['conc_RE'].str.count(r'\[A-Z0-9\]')
                    
                    # Ordina per specificità (più specifici prima)
                    df_temp = df_temp.sort_values('specificita', ascending=True)
                    
                    regex_per_lunghezza[lungh] = df_temp
            
            # Contatori per statistiche
            successi = 0
            errori_multipli = 0
            fallimenti = 0
            
            # Itera attraverso le lunghezze uniche
            for lunghezza in df_ZPM4R_GL_T_FL['Liv.Sede'].unique():
                if pd.notna(lunghezza) and lunghezza in regex_per_lunghezza:
                    
                    mask_target = df_ZPM4R_GL_T_FL['Liv.Sede'] == lunghezza
                    regex_df = regex_per_lunghezza[lunghezza]
                    
                    for idx in df_ZPM4R_GL_T_FL[mask_target].index:
                        stringa_da_verificare = df_ZPM4R_GL_T_FL.loc[idx, 'conc_RE']
                        
                        if pd.isna(stringa_da_verificare) or str(stringa_da_verificare).strip() == '':
                            continue
                        
                        # Lista per raccogliere le corrispondenze
                        match_trovati = []
                        specificita_match = None
                        
                        # Testa contro tutte le regex di questa lunghezza
                        for _, regex_row in regex_df.iterrows():
                            pattern = regex_row['conc_RE']
                            
                            if pd.isna(pattern) or str(pattern).strip() == '':
                                continue
                            
                            try:
                                if re.fullmatch(pattern, str(stringa_da_verificare)):
                                    current_specificita = regex_row['specificita']
                                    
                                    # Se è il primo match, salvalo
                                    if specificita_match is None:
                                        specificita_match = current_specificita
                                    
                                    # ✅ Aggiungi solo se ha la STESSA specificità del primo match
                                    if current_specificita == specificita_match:
                                        match_trovati.append({
                                            'pattern': pattern,
                                            'prof_catalogo': regex_row['Prof.Catalogo'],
                                            'specificita': current_specificita
                                        })
                                    else:
                                        # Abbiamo trovato un match con specificità diversa
                                        # Dato che sono ordinati, possiamo uscire
                                        break
                                        
                            except re.error as e:
                                self.log_message(f"⚠ Pattern regex non valido: '{pattern}' - {str(e)}", "warning")
                                continue
                        
                        # Valuta il risultato
                        if len(match_trovati) == 1:
                            # Successo: esattamente una corrispondenza
                            df_ZPM4R_GL_T_FL.loc[idx, 'result'] = True
                            df_ZPM4R_GL_T_FL.loc[idx, 'valoreAtteso'] = match_trovati[0]['prof_catalogo']
                            successi += 1
                        elif len(match_trovati) > 1:
                            # Errore: multiple corrispondenze DELLA STESSA SPECIFICITÀ
                            df_ZPM4R_GL_T_FL.loc[idx, 'result'] = 'ERRORE_MULTIPLO'
                            patterns_list = [m['pattern'] for m in match_trovati]
                            df_ZPM4R_GL_T_FL.loc[idx, 'valoreAtteso'] = f"Trovate {len(match_trovati)} corrispondenze con specificità {specificita_match}"
                            errori_multipli += 1
                            self.log_message(f"⚠ Errore: stringa '{stringa_da_verificare}' corrisponde a {len(match_trovati)} pattern della stessa specificità:", "warning")
                            for p in patterns_list:
                                self.log_message(f"    - {p}", "warning")
                        else:
                            # Fallimento: nessuna corrispondenza
                            df_ZPM4R_GL_T_FL.loc[idx, 'result'] = False
                            fallimenti += 1
            
            # Log dei risultati
            self.log_message("✓ Verifica completata", "success")
            self.log_message(f"  - Successi: {successi}", "info")
            self.log_message(f"  - Errori multipli: {errori_multipli}", "error" if errori_multipli > 0 else "info")
            self.log_message(f"  - Fallimenti: {fallimenti}", "warning" if fallimenti > 0 else "info")
            
            return df_ZPM4R_GL_T_FL
            
        except Exception as e:
            self.log_message(f"✗ ERRORE durante la verifica regex: {str(e)}", "error")
            return df_ZPM4R_GL_T_FL
    
    def load_csv(self):
        """Carica il file CSV in un DataFrame"""
        try:
            self.log_message("STEP 1: Lettura file CSV...", "info")
            
            # Leggi il file CSV
            self.df = pd.read_csv(self.file_path, sep=';', encoding='utf-8')
            
            # Informazioni sul file caricato
            num_rows, num_cols = self.df.shape
            self.log_message(f"✓ File caricato con successo", "success")
            self.log_message(f"  - Righe: {num_rows}", "debug")
            self.log_message(f"  - Colonne: {num_cols}", "debug")
            self.log_message(f"  - Colonne presenti: {', '.join(self.df.columns.tolist())}", "debug")
            
            # Mostra le prime righe come anteprima
            self.log_message("  - Prime 3 righe:", "debug")
            for idx, row in self.df.head(3).iterrows():
                self.log_message(f"    Riga {idx + 1}: {dict(row)}", "debug")
            
            return True
            
        except FileNotFoundError:
            self.log_message(f"✗ ERRORE: File non trovato: {self.file_path}", "error")
            return False
            
        except pd.errors.EmptyDataError:
            self.log_message("✗ ERRORE: Il file CSV è vuoto", "error")
            return False
            
        except pd.errors.ParserError as e:
            self.log_message(f"✗ ERRORE: Impossibile analizzare il file CSV", "error")
            self.log_message(f"  Dettaglio: {str(e)}", "error")
            return False
            
        except UnicodeDecodeError:
            # Prova con encoding diversi
            self.log_message("⚠ Tentativo con encoding alternativo...", "warning")
            try:
                self.df = pd.read_csv(self.file_path, sep=';', encoding='latin-1')
                num_rows, num_cols = self.df.shape
                self.log_message(f"✓ File caricato con encoding latin-1", "success")
                self.log_message(f"  - Righe: {num_rows}", "debug")
                self.log_message(f"  - Colonne: {num_cols}", "debug")
                return True
            except Exception as e:
                self.log_message(f"✗ ERRORE: Impossibile leggere il file con nessun encoding", "error")
                self.log_message(f"  Dettaglio: {str(e)}", "error")
                return False
            
        except Exception as e:
            self.log_message(f"✗ ERRORE generico durante il caricamento del file", "error")
            self.log_message(f"  Dettaglio: {str(e)}", "error")
            return False
    
    def process_fl_columns(self):
        """Aggiunge colonne derivate dalla colonna FL"""
        try:
            self.log_message("STEP 2: Elaborazione colonna FL...", "info")
            
            # Verifica che la colonna FL esista
            if 'FL' not in self.df.columns:
                self.log_message("✗ ERRORE: La colonna 'FL' non è presente nel file CSV", "error")
                return False
            
            # Calcola lunghezza (numero di '-' + 1)
            self.df['lunghezza'] = self.df['FL'].apply(
                lambda x: x.count('-') + 1 if pd.notna(x) else None
            )
            
            # Estrai tutti i livelli
            self.df['liv_1'] = self.df['FL'].str[0:3]
            self.df['liv_2'] = self.df['FL'].str[4:8]
            self.df['liv_3'] = self.df['FL'].str[9:11]
            self.df['liv_4'] = self.df['FL'].str[12:15]
            self.df['liv_5'] = self.df['FL'].str[16:18]
            self.df['liv_6'] = self.df['FL'].str[18:21]
            
            # Crea RegExp per i livelli 3, 4, 5, 6 sostituendo 'x' con '[A-Z0-9]'
            self.df['liv_3_RE'] = self.df['liv_3'].str.replace('x', '[A-Z0-9]', regex=False)
            self.df['liv_4_RE'] = self.df['liv_4'].str.replace('x', '[A-Z0-9]', regex=False)
            self.df['liv_5_RE'] = self.df['liv_5'].str.replace('x', '[A-Z0-9]', regex=False)
            self.df['liv_6_RE'] = self.df['liv_6'].str.replace('x', '[A-Z0-9]', regex=False)
            # Uso Regex=False per evitare considerare la x come pattern regex

            # Crea una colonna con i campi concatenati
            def create_conc_re(row):
                lungh = row['lunghezza']
                
                if lungh == 6:
                    return f"{row['liv_6_RE']}_{row['liv_5_RE']}_{row['liv_4_RE']}_{lungh}"
                elif lungh == 5:
                    return f"{row['liv_5_RE']}_{row['liv_4_RE']}_{row['liv_3_RE']}_{lungh}"
                elif lungh == 4:
                    return f"{row['liv_4_RE']}_{row['liv_3_RE']}_{lungh}"
                elif lungh == 3:
                    return f"{row['liv_3_RE']}_{lungh}"
                else:
                    return None

            # Applica la funzione a tutte le righe
            self.df['conc_RE'] = self.df.apply(create_conc_re, axis=1)                     

            
            # Log delle colonne aggiunte
            self.log_message("✓ Colonne elaborate con successo", "success")
            self.log_message(f"  - Colonne aggiunte: lunghezza, liv_1, liv_2, liv_3, liv_4, liv_5, liv_6, RegExp", "debug")
            
            # Mostra alcuni esempi
            self.log_message("  - Esempi di elaborazione:", "debug")
            for idx in range(min(3, len(self.df))):
                fl_val = self.df.loc[idx, 'FL']
                lungh = self.df.loc[idx, 'lunghezza']
                if (lungh > 2):
                    regexp = self.df.loc[idx, 'conc_RE']
                    self.log_message(f"    FL: '{fl_val}' → Lunghezza: {lungh}, 'conc_RE': '{regexp}'", "debug")
                else:
                    self.log_message(f"    FL: '{fl_val}' → Lunghezza: {lungh}", "debug")
            
            return True
            
        except Exception as e:
            self.log_message(f"✗ ERRORE durante l'elaborazione della colonna FL", "error")
            self.log_message(f"  Dettaglio: {str(e)}", "error")
            return False
    
    def log_message(self, message, msg_type="info"):
        """Aggiunge un messaggio al log con timestamp e colore"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        formatted_message = f"[{timestamp}] {message}"
        
        # Definizione colori per tipo di messaggio
        colors = {
            "info": QColor("#0066CC"),
            "success": QColor("#008800"),
            "error": QColor("#CC0000"),
            "warning": QColor("#FF8800"),
            "debug": QColor("#888888")
        }
        
        color = colors.get(msg_type, QColor("#000000"))
        
        # Aggiungi il messaggio colorato
        self.log_text.setTextColor(color)
        self.log_text.append(formatted_message)
        
        # Scroll automatico all'ultima riga
        cursor = self.log_text.textCursor()
        cursor.movePosition(QTextCursor.End)
        self.log_text.setTextCursor(cursor)
        
        # Aggiorna l'interfaccia
        QApplication.processEvents()


def main():
    app = QApplication(sys.argv)
    window = SAPVerifierGUI()
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()