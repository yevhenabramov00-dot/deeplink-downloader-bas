![Excel Image Downloader Banner](banner.png)
# Excel Product Image & PDF Downloader (VBA Macro)

> **Language / Sprache:** [English](#english) · [Deutsch](#deutsch)

## English

### Overview

Manually downloading product media from supplier spreadsheets and renaming files to match SAP conventions is repetitive and error-prone. This Excel VBA macro automates the entire workflow—batch-downloading product images and PDF documents directly from deeplinks and naming them automatically in one click.

### Key Features

* **Automated Batch Download:** Scans the active worksheet for HTTP/HTTPS deeplinks and saves all files into your chosen folder.
* **Standardized SAP Naming:**
  * **Images:** Automatically saved as `00<SAP ID>PI00.jpg`, `00<SAP ID>PI01.jpg`, etc. (preserving original extensions such as `.jpg`, `.png`, `.webp`).
  * **PDFs (Datasheets / Manuals):** Automatically detected and saved as `00<SAP ID>DS00.pdf`, `00<SAP ID>DS01.pdf`, etc., using a separate counter so image numbering stays unaffected.
* **Flexible Input Layouts:** Supports **horizontal** layouts (multiple columns per product), **vertical** layouts (stacked rows, with or without repeated SAP IDs), and **multi-link cells** (multiple URLs in one cell separated by `;`, spaces, or line breaks).
* **Built-in Retry & Stability:** Automatically retries slow or temporarily throttled servers up to **3 times** (with a 2-second pause between attempts) and works seamlessly on both 32-bit and 64-bit Excel.
* **Error Logging & Recovery:** Failed or blocked links (e.g., `403 Forbidden`, `404 Not Found`) are logged in a dedicated **`Download_Errors`** tab without stopping the batch. Use **`RetryDownloadErrors`** to re-run only the failed entries.

### Installation

You can install the macro in under 2 minutes by pasting the code directly into Excel:

1. Open Excel, go to the **Developer** tab, and click **Visual Basic** *(or simply press **`Alt + F11`**)*.
2. In the top menu, click **Insert → Module**.
3. Copy the full VBA code (from the `.txt` file or repository), paste it into the blank window, and press **`Ctrl + S`** to save.
4. **Save it permanently across all Excel files:** To make the macro available in every workbook you open (via `PERSONAL.XLSB`), follow this short step-by-step video guide:
   * 📺 **How to save a macro in Excel:** [Watch on YouTube](https://www.youtube.com/watch?v=Glcg5KIPkK8)

### Usage

1. Open your product spreadsheet and make sure the active sheet has **SAP IDs in Column A** and **deeplinks starting in Column B** (data starting from Row 2).
2. Press **`Alt + F8`**, select **`DownloadProductImages`**, and click **Run**.
3. Choose the destination folder and wait for the completion summary.
4. *(Optional)* If any links fail, check the **`Download_Errors`** sheet and run **`RetryDownloadErrors`** via **`Alt + F8`** to retry only the failed items.

---

![Excel Image Downloader Banner](banner2.png)
## Deutsch

### Überblick

Das manuelle Herunterladen von Produktmedien aus Lieferantenlisten und die anschließende Umbenennung nach SAP-Konvention ist zeitaufwendig und fehleranfällig. Dieses Excel-VBA-Makro automatisiert den gesamten Prozess – Produktbilder und PDF-Dokumente werden per Batch-Download direkt über Deeplinks abgerufen und automatisch korrekt benannt.

### Funktionsumfang

* **Automatisierter Batch-Download:** Liest alle HTTP/HTTPS-Deeplinks im aktiven Tabellenblatt aus und speichert alle Dateien in einem gewählten Zielordner.
* **Einheitliche SAP-Benennung:**
  * **Bilder:** Automatische Benennung als `00<SAP ID>PI00.jpg`, `00<SAP ID>PI01.jpg` usw. (unter Beibehaltung der Original-Dateiendung wie `.jpg`, `.png`, `.webp`).
  * **PDFs (Datenblätter / Anleitungen):** Werden automatisch erkannt und als `00<SAP ID>DS00.pdf`, `00<SAP ID>DS01.pdf` usw. gespeichert – mit eigenem Zähler, sodass die Bildnummerierung unbeeinflusst bleibt.
* **Flexible Tabellenstrukturen:** Unterstützt **horizontale** Layouts (mehrere Spalten pro Produkt), **vertikale** Layouts (untereinander gelistete Zeilen, mit oder ohne wiederholte SAP-ID) sowie **mehrere Links in einer Zelle** (getrennt durch `;`, Leerzeichen oder Zeilenumbrüche).
* **Automatischer Retry & Kompatibilität:** Wiederholt langsame oder kurzzeitig blockierte Serveranfragen automatisch bis zu **3-mal** (mit 2 Sekunden Pause) und funktioniert zuverlässig in 32-Bit- und 64-Bit-Excel.
* **Fehlerprotokoll & Nachbearbeitung:** Nicht erreichbare oder gesperrte Links (z. B. `403 Forbidden`, `404 Not Found`) werden ohne Abbruch im Tabellenblatt **`Download_Errors`** protokolliert. Mit **`RetryDownloadErrors`** lassen sich gezielt nur diese Einträge erneut herunterladen.

### Installation

Die Einrichtung dauert weniger als 2 Minuten durch direktes Einfügen des Codes in Excel:

1. Öffnen Sie Excel, wechseln Sie auf die Registerkarte **Entwicklertools** und klicken Sie auf **Visual Basic** *(oder drücken Sie direkt **`Alt + F11`**)*.
2. Klicken Sie im Menü auf **Einfügen → Modul**.
3. Kopieren Sie den gesamten VBA-Code (aus der `.txt`-Datei oder dem Repository), fügen Sie ihn in das leere Fenster ein und speichern Sie mit **`Strg + S`**.
4. **Dauerhaft für alle Excel-Dateien speichern:** Wie Sie das Makro dauerhaft in Excel speichern (über `PERSONAL.XLSB`), zeigt diese kurze Videoanleitung:
   * 📺 **Makro in Excel speichern:** [Auf YouTube ansehen](https://www.youtube.com/watch?v=Glcg5KIPkK8)

### Nutzung

1. Öffnen Sie Ihre Produktliste und wechseln Sie auf das Tabellenblatt mit den **SAP-IDs in Spalte A** und den **Deeplinks ab Spalte B** (Daten ab Zeile 2).
2. Drücken Sie **`Alt + F8`**, wählen Sie **`DownloadProductImages`** und klicken Sie auf **Ausführen**.
3. Wählen Sie den gewünschten Zielordner aus und warten Sie auf die Abschlussmeldung.
4. *(Optional)* Bei fehlgeschlagenen Downloads prüfen Sie das Tabellenblatt **`Download_Errors`** und starten Sie über **`Alt + F8`** das Makro **`RetryDownloadErrors`**, um gezielt nur diese Links erneut abzurufen.
