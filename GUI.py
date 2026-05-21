import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from bs4 import BeautifulSoup
from openpyxl import load_workbook
from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)


@dataclass(frozen=True)
class VariantKey:
    lp: str
    activity: str
    disability_type: str
    ability: str
    support: str
    frequency: str


class AppConfig:
    EXCEL_FILE_NAME = "opisy.xlsx"
    FIRST_LP = 1
    LAST_LP = 32

    @classmethod
    def target_lps(cls) -> set[str]:
        return {str(number) for number in range(cls.FIRST_LP, cls.LAST_LP + 1)}


class TextTools:
    @staticmethod
    def clean(value: object) -> str:
        if value is None:
            return ""

        return " ".join(str(value).replace("\xa0", " ").split()).strip()

    @staticmethod
    def normalize(value: object) -> str:
        return TextTools.clean(value).lower()

    @staticmethod
    def normalize_lp(value: object) -> str:
        text = TextTools.clean(value)

        if text.endswith(".0"):
            text = text[:-2]

        return text

    @staticmethod
    def normalize_activity(value: object) -> str:
        text = TextTools.normalize(value)

        replacements = {
            "zmiana pozycji ciała": "zmiany pozycji ciała",
            "zmiana pozycji ciala": "zmiany pozycji ciała",
            "zmiany pozycji ciala": "zmiany pozycji ciała",
        }

        return replacements.get(text, text)

    @staticmethod
    def normalize_disability(value: object) -> str:
        text = TextTools.normalize(value)

        replacements = {
            "fizyczna": "fizyczna",
            "sensoryczna": "sensoryczna",
            "intelektualna": "intelektualna",
            "psychiczna": "psychiczna",
        }

        return replacements.get(text, text)

    @staticmethod
    def normalize_ability(value: object) -> str:
        text = TextTools.clean(value).upper()

        if text == "TAK":
            return "TAK"

        if text == "NIE":
            return "NIE"

        return text

    @staticmethod
    def normalize_support(value: object) -> str:
        text = TextTools.clean(value).upper()

        if text.startswith("WT"):
            return "WT"

        if text.startswith("WC"):
            return "WC"

        if text.startswith("WP"):
            return "WP"

        if text.startswith("WS"):
            return "WS"

        if text in {"", "-"}:
            return "-"

        return text

    @staticmethod
    def normalize_frequency(value: object) -> str:
        text = TextTools.clean(value).upper()

        if text.startswith("A"):
            return "A"

        if text.startswith("B"):
            return "B"

        if text.startswith("C"):
            return "C"

        if text.startswith("D"):
            return "D"

        if text in {"", "-"}:
            return "-"

        return text


class ExcelDescriptionRepository:
    """
    Plik opisy.xlsx:

    A = LP
    B = Czynność
    C = Rodzaj niepełnosprawności
    D = Zdolność
    E = Rodzaj wymaganego wsparcia
    F = Częstotliwość wymaganego wsparcia
    G = Opis
    """

    def __init__(self, excel_path: Path):
        self.excel_path = excel_path
        self.descriptions: dict[VariantKey, str] = {}

    def load(self) -> None:
        if not self.excel_path.exists():
            raise FileNotFoundError(
                f"Nie znaleziono pliku {self.excel_path.name}.\n\n"
                f"Umieść {self.excel_path.name} w tym samym folderze co main.py."
            )

        workbook = load_workbook(self.excel_path, data_only=True)
        sheet = workbook.active

        descriptions: dict[VariantKey, str] = {}

        for row in sheet.iter_rows(values_only=True):
            lp = TextTools.normalize_lp(row[0] if len(row) > 0 else "")
            activity = TextTools.clean(row[1] if len(row) > 1 else "")
            disability_type = TextTools.clean(row[2] if len(row) > 2 else "")
            ability = TextTools.clean(row[3] if len(row) > 3 else "")
            support = TextTools.clean(row[4] if len(row) > 4 else "")
            frequency = TextTools.clean(row[5] if len(row) > 5 else "")
            description = TextTools.clean(row[6] if len(row) > 6 else "")

            if self._is_header_row(lp, activity, disability_type, ability):
                continue

            if not lp or not activity or not disability_type or not ability or not description:
                continue

            ability_normalized = TextTools.normalize_ability(ability)
            support_normalized = TextTools.normalize_support(support)
            frequency_normalized = TextTools.normalize_frequency(frequency)

            if ability_normalized == "TAK":
                support_normalized = "-"
                frequency_normalized = "-"

            key = VariantKey(
                lp=lp,
                activity=TextTools.normalize_activity(activity),
                disability_type=TextTools.normalize_disability(disability_type),
                ability=ability_normalized,
                support=support_normalized,
                frequency=frequency_normalized,
            )

            descriptions[key] = description

        if not descriptions:
            raise ValueError(
                "Nie znaleziono opisów w opisy.xlsx.\n\n"
                "Sprawdź, czy dane są w kolumnach A-G."
            )

        self.descriptions = descriptions

    @staticmethod
    def _is_header_row(lp: str, activity: str, disability_type: str, ability: str) -> bool:
        combined = " ".join(
            [
                TextTools.normalize(lp),
                TextTools.normalize(activity),
                TextTools.normalize(disability_type),
                TextTools.normalize(ability),
            ]
        )

        return (
            "lp" in combined
            or "czynność" in combined
            or "rodzaj niepełnosprawności" in combined
            or "zdolność" in combined
        )

    def get_description(self, key: VariantKey) -> str:
        description = self.descriptions.get(key)

        if description:
            return description

        raise ValueError(
            f"{key.lp} / {key.activity} / {key.disability_type} / "
            f"{key.ability} / {key.support} / {key.frequency}"
        )


class HtmlAssessmentParser:
    DISABILITY_TYPES = {
        "fizyczna",
        "sensoryczna",
        "intelektualna",
        "psychiczna",
    }

    def __init__(self, html_path: Path, target_lps: set[str]):
        self.html_path = html_path
        self.target_lps = target_lps

    def parse(self) -> list[VariantKey]:
        if not self.html_path.exists():
            raise FileNotFoundError(f"Nie znaleziono pliku HTML:\n{self.html_path}")

        html = self._read_html_file(self.html_path)
        soup = BeautifulSoup(html, "lxml")

        table = soup.find("table", {"id": "2"})

        if table is None:
            table = self._find_best_table(soup)

        if table is None:
            raise ValueError("Nie znaleziono tabeli z oceną w pliku HTML.")

        rows = table.find_all("tr")

        variants: list[VariantKey] = []
        found_lps: set[str] = set()

        for row_index, row in enumerate(rows):
            cells = row.find_all("td")
            texts = [TextTools.clean(cell.get_text(" ", strip=True)) for cell in cells]

            if len(texts) < 4:
                continue

            lp = TextTools.normalize_lp(texts[0])

            if lp not in self.target_lps:
                continue

            if lp in found_lps:
                continue

            if len(texts) < 2:
                continue

            activity = TextTools.normalize_activity(texts[1])

            variant = self._parse_activity_block(
                rows=rows,
                start_index=row_index,
                lp=lp,
                activity=activity,
            )

            if variant is not None:
                variants.append(variant)
                found_lps.add(lp)

        variants.sort(key=lambda item: int(item.lp))

        if not variants:
            raise ValueError(
                "HTML został wczytany, ale nie znaleziono żadnej pozycji z wpisanym TAK albo NIE.\n\n"
                "Sprawdź, czy zapisany HTML zawiera tabelę z oceną."
            )

        return variants

    @staticmethod
    def _read_html_file(path: Path) -> str:
        raw = path.read_bytes()

        for encoding in ("utf-8", "cp1250", "windows-1250", "iso-8859-2"):
            try:
                return raw.decode(encoding)
            except UnicodeDecodeError:
                continue

        return raw.decode("utf-8", errors="replace")

    @staticmethod
    def _find_best_table(soup: BeautifulSoup):
        tables = soup.find_all("table")

        for table in tables:
            text = TextTools.normalize(table.get_text(" ", strip=True))

            if (
                "czynność" in text
                and "rodzaj" in text
                and "niepełnosprawności" in text
            ):
                return table

        return None

    def _parse_activity_block(
        self,
        rows,
        start_index: int,
        lp: str,
        activity: str,
    ) -> Optional[VariantKey]:
        for offset in range(4):
            current_index = start_index + offset

            if current_index >= len(rows):
                break

            cells = rows[current_index].find_all("td")
            texts = [TextTools.clean(cell.get_text(" ", strip=True)) for cell in cells]

            if not texts:
                continue

            parsed = (
                self._parse_first_row(texts)
                if offset == 0
                else self._parse_next_row(texts)
            )

            if parsed is None:
                continue

            disability_type, ability, support, frequency = parsed

            disability_normalized = TextTools.normalize_disability(disability_type)
            ability_normalized = TextTools.normalize_ability(ability)

            if disability_normalized not in self.DISABILITY_TYPES:
                continue

            if ability_normalized not in {"TAK", "NIE"}:
                continue

            support_normalized = TextTools.normalize_support(support)
            frequency_normalized = TextTools.normalize_frequency(frequency)

            if ability_normalized == "TAK":
                support_normalized = "-"
                frequency_normalized = "-"

            return VariantKey(
                lp=lp,
                activity=activity,
                disability_type=disability_normalized,
                ability=ability_normalized,
                support=support_normalized,
                frequency=frequency_normalized,
            )

        return None

    @staticmethod
    def _parse_first_row(texts: list[str]) -> Optional[tuple[str, str, str, str]]:
        if len(texts) < 7:
            return None

        return texts[3], texts[4], texts[5], texts[6]

    @staticmethod
    def _parse_next_row(texts: list[str]) -> Optional[tuple[str, str, str, str]]:
        if len(texts) < 4:
            return None

        return texts[0], texts[1], texts[2], texts[3]


class DescriptionService:
    def __init__(self, excel_path: Path):
        self.repository = ExcelDescriptionRepository(excel_path)
        self.repository.load()

    def generate_from_html(self, html_path: Path) -> str:
        parser = HtmlAssessmentParser(
            html_path=html_path,
            target_lps=AppConfig.target_lps(),
        )

        variants = parser.parse()

        descriptions: list[str] = []
        skipped: list[str] = []

        for variant in variants:
            try:
                description = self.repository.get_description(variant)
                descriptions.append(description)
            except ValueError as error:
                skipped.append(str(error))

        if not descriptions:
            raise ValueError(
                "Znaleziono dane w HTML, ale nie udało się dopasować żadnego opisu z opisy.xlsx.\n\n"
                "Sprawdź, czy warianty z HTML istnieją w Excelu."
            )

        result = "\n\n".join(descriptions)

        if skipped:
            result += (
                "\n\n---\n"
                "Pominięto pozycje bez dopasowanego opisu w opisy.xlsx:\n"
                + "\n".join(skipped)
            )

        return result


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()

        self.setWindowTitle("Generator opisów")
        self.resize(960, 700)

        self.excel_path = Path(AppConfig.EXCEL_FILE_NAME)
        self.service: Optional[DescriptionService] = None

        self.title_label = QLabel("Generator opisów")
        self.title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.title_label.setFont(QFont("Arial", 24, QFont.Weight.Bold))

        self.status_label = QLabel(
            "Excel opisy.xlsx ładuje się automatycznie. Wczytaj ręcznie plik HTML."
        )
        self.status_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_label.setWordWrap(True)

        self.description_text = QTextEdit()
        self.description_text.setPlaceholderText(
            "Po wczytaniu HTML tutaj pojawią się opisy z kolumny G..."
        )
        self.description_text.setFont(QFont("Arial", 14))
        self.description_text.setMinimumHeight(430)

        self.load_html_button = QPushButton("Wczytaj HTML i generuj opis")
        self.reload_excel_button = QPushButton("Odśwież opisy.xlsx")
        self.copy_button = QPushButton("Kopiuj opis")
        self.clear_button = QPushButton("Wyczyść")

        self.load_html_button.clicked.connect(self.choose_html_and_generate)
        self.reload_excel_button.clicked.connect(self.reload_excel)
        self.copy_button.clicked.connect(self.copy_description)
        self.clear_button.clicked.connect(self.clear_description)

        self._build_ui()
        self._load_excel()

    def _build_ui(self) -> None:
        central = QWidget()
        layout = QVBoxLayout(central)

        layout.addWidget(self.title_label)
        layout.addWidget(self.status_label)
        layout.addWidget(self.load_html_button)
        layout.addWidget(self.reload_excel_button)
        layout.addWidget(self.description_text)
        layout.addWidget(self.copy_button)
        layout.addWidget(self.clear_button)

        self.setCentralWidget(central)

    def _load_excel(self) -> None:
        try:
            self.service = DescriptionService(self.excel_path)
            self.status_label.setText(
                f"Wczytano {AppConfig.EXCEL_FILE_NAME}. "
                "Teraz kliknij: Wczytaj HTML i generuj opis."
            )
        except Exception as error:
            self.service = None
            self.status_label.setText(f"Nie udało się wczytać {AppConfig.EXCEL_FILE_NAME}.")
            QMessageBox.critical(self, "Błąd opisy.xlsx", str(error))

    def reload_excel(self) -> None:
        self._load_excel()

        if self.service is not None:
            QMessageBox.information(
                self,
                "OK",
                f"Odświeżono {AppConfig.EXCEL_FILE_NAME}.",
            )

    def choose_html_and_generate(self) -> None:
        if self.service is None:
            QMessageBox.warning(
                self,
                "Brak opisy.xlsx",
                f"Najpierw musi być poprawnie wczytany plik {AppConfig.EXCEL_FILE_NAME}.",
            )
            return

        selected_file, _ = QFileDialog.getOpenFileName(
            self,
            "Wybierz plik HTML",
            "",
            "Pliki HTML (*.html *.htm);;Wszystkie pliki (*)",
        )

        if not selected_file:
            return

        self._generate(Path(selected_file))

    def _generate(self, html_path: Path) -> None:
        if self.service is None:
            QMessageBox.warning(
                self,
                "Brak opisy.xlsx",
                f"Nie wczytano pliku {AppConfig.EXCEL_FILE_NAME}.",
            )
            return

        try:
            result = self.service.generate_from_html(html_path)
            self.description_text.setPlainText(result)
            self.status_label.setText(f"Wygenerowano opisy z pliku: {html_path.name}")
        except Exception as error:
            QMessageBox.critical(
                self,
                "Błąd generowania",
                str(error),
            )

    def copy_description(self) -> None:
        text = self.description_text.toPlainText().strip()

        if not text:
            QMessageBox.warning(
                self,
                "Brak opisu",
                "Nie ma jeszcze opisu do skopiowania.",
            )
            return

        QApplication.clipboard().setText(text)
        QMessageBox.information(
            self,
            "Skopiowano",
            "Opis został skopiowany do schowka.",
        )

    def clear_description(self) -> None:
        self.description_text.clear()
        self.status_label.setText(
            f"Wczytano {AppConfig.EXCEL_FILE_NAME}. "
            "Teraz kliknij: Wczytaj HTML i generuj opis."
        )


def main() -> None:
    app = QApplication(sys.argv)

    app.setStyleSheet("""
        QWidget {
            background-color: #f5f7fb;
            color: #111111;
            font-size: 15px;
        }

        QLabel {
            color: #111111;
            background-color: transparent;
            padding: 6px;
        }

        QTextEdit {
            background-color: #ffffff;
            color: #000000;
            border: 2px solid #374151;
            border-radius: 8px;
            padding: 12px;
            selection-background-color: #2563eb;
            selection-color: #ffffff;
        }

        QPushButton {
            background-color: #2563eb;
            color: #ffffff;
            border: none;
            border-radius: 8px;
            padding: 12px;
            font-size: 16px;
            font-weight: bold;
        }

        QPushButton:hover {
            background-color: #1d4ed8;
        }

        QPushButton:pressed {
            background-color: #1e40af;
        }

        QMessageBox {
            background-color: #ffffff;
            color: #000000;
        }

        QMessageBox QLabel {
            color: #000000;
            background-color: #ffffff;
        }

        QFileDialog {
            background-color: #ffffff;
            color: #000000;
        }
    """)

    window = MainWindow()
    window.show()

    sys.exit(app.exec())


if __name__ == "__main__":
    main()