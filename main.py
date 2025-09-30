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
        
        # Qui implementerai la logica di verifica nei prossimi passi
        self.log_message("STEP 3: Verifica codici SAP...", "info")
        try:
            with SAP_Connection.SAPGuiConnection() as sap:
                if sap.is_connected():
                    session = sap.get_session()
                    if session:
                        self.log_message("Estrazione dati tabella ZPMR_CTRL_ASS", 'info')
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
            df_ZPM4R_GL_T_FL = SAP_Transactions.get_ZPM4R_GL_T_FL()

        self.log_message("Processo completato!", "success")
        
        # Riabilita i bottoni
        self.verify_btn.setEnabled(True)
        self.select_btn.setEnabled(True)
    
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
                    return f"{row['liv_6_RE']}-{row['liv_5_RE']}-{row['liv_4_RE']}-{lungh}"
                elif lungh == 5:
                    return f"{row['liv_5_RE']}-{row['liv_4_RE']}-{row['liv_3_RE']}-{lungh}"
                elif lungh == 4:
                    return f"{row['liv_4_RE']}-{row['liv_3_RE']}-{lungh}"
                elif lungh == 3:
                    return f"{row['liv_3_RE']}-{lungh}"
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