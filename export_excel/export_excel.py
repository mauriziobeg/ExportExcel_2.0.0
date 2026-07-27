import os
import shutil
import tempfile
import datetime
import gc
import re

from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtGui import QFont, QIcon
from qgis.PyQt.QtWidgets import (
    QAction,
    QComboBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
)

from qgis.core import QgsProject, QgsSettings, QgsVectorFileWriter


class ExportExcel:

    def __init__(self, iface):
        self.iface = iface
        self.action = None

    # --------------------------------------------------
    # GUI
    # --------------------------------------------------
    def initGui(self):
        plugin_dir = os.path.dirname(os.path.abspath(__file__))
        icon_path = os.path.join(plugin_dir, "icon.png")

        if os.path.exists(icon_path):
            self.action = QAction(
                QIcon(icon_path),
                "Export Excel",
                self.iface.mainWindow(),
            )
        else:
            self.action = QAction(
                "Export Excel",
                self.iface.mainWindow(),
            )

        self.action.triggered.connect(self.run)
        self.iface.addToolBarIcon(self.action)
        self.iface.addPluginToMenu("Export Excel", self.action)

    def unload(self):
        if self.action is not None:
            self.iface.removeToolBarIcon(self.action)
            self.iface.removePluginMenu("Export Excel", self.action)

    # --------------------------------------------------
    # MAIN
    # --------------------------------------------------
    def run(self):
        layer = self.iface.activeLayer()

        if layer is None or not layer.isValid():
            self.iface.messageBar().pushCritical(
                "Errore",
                "Nessun layer vettoriale valido selezionato.",
            )
            return

        if layer.selectedFeatureCount() == 0:
            self.iface.messageBar().pushCritical(
                "Errore",
                "Nessuna feature selezionata nel layer attivo.",
            )
            return

        settings = QgsSettings()
        base_key = f"export_excel/presets/{layer.id()}"

        preset_names = settings.value(
            f"{base_key}/names",
            [],
            type=list,
        )

        preset_names = list(
            dict.fromkeys(
                str(name).strip()
                for name in preset_names
                if str(name).strip()
            )
        )

        fields = {
            field.name(): field
            for field in layer.fields()
        }
        layer_field_names = list(fields.keys())

        # --------------------------------------------------
        # DIALOG
        # --------------------------------------------------
        dialog = QDialog(self.iface.mainWindow())
        dialog.setWindowTitle("Export Excel — TEST STILE QGIS 2.0.0")
        dialog.resize(1000, 650)
        dialog.setMinimumSize(900, 560)

        dialog.setStyleSheet(
            """
            QDialog {
                background-color: #e9ecef;
            }

            QLabel {
                color: #2f3337;
                font-size: 10pt;
                font-weight: 500;
                background: transparent;
            }

            QComboBox {
                min-height: 30px;
                padding: 2px 30px 2px 8px;
                background-color: #ffffff;
                border: 1px solid #7f878f;
                border-radius: 3px;
                color: #25282b;
                selection-background-color: #b7d7b2;
            }

            QComboBox:hover {
                border-color: #5f676f;
            }

            QComboBox:focus {
                border: 1px solid #589442;
            }

            QComboBox::drop-down {
                subcontrol-origin: padding;
                subcontrol-position: top right;
                width: 28px;
                border-left: 1px solid #8c939a;
                background-color: #f1f3f4;
            }

            QComboBox::drop-down:hover {
                background-color: #e2e5e7;
            }

            QComboBox::down-arrow {
                width: 12px;
                height: 12px;
            }

            QAbstractItemView {
                background-color: #ffffff;
                border: 1px solid #7f878f;
                selection-background-color: #b7d7b2;
                selection-color: #202224;
            }

            QListWidget {
                background-color: #ffffff;
                border: 1px solid #777f87;
                border-radius: 3px;
                padding: 3px;
                font-size: 10pt;
                color: #25282b;
                alternate-background-color: #f1f3f4;
                outline: none;
            }

            QListWidget::item {
                min-height: 26px;
                padding: 3px 6px;
                border-bottom: 1px solid #d9dde0;
            }

            QListWidget::item:selected {
                background-color: #b7d7b2;
                color: #202224;
            }

            QListWidget::item:hover {
                background-color: #e4efe1;
            }

            QPushButton {
                min-height: 30px;
                padding: 4px 12px;
                background-color: #f5f6f7;
                border: 1px solid #7f878f;
                border-radius: 3px;
                color: #25282b;
            }

            QPushButton:hover {
                background-color: #e7e9eb;
                border-color: #5f676f;
            }

            QPushButton:pressed {
                background-color: #d7dadd;
            }

            QPushButton:disabled {
                background-color: #e1e3e5;
                color: #8c9298;
                border-color: #b7bcc1;
            }

            QPushButton#exportButton {
                min-width: 110px;
                font-weight: 600;
                color: #ffffff;
                background-color: #589442;
                border: 1px solid #477a35;
            }

            QPushButton#exportButton:hover {
                background-color: #4e873a;
                border-color: #3f6f2f;
            }

            QPushButton#exportButton:pressed {
                background-color: #426f32;
            }

            QScrollBar:vertical {
                background: #eceff1;
                width: 14px;
                margin: 0;
                border-left: 1px solid #d0d4d7;
            }

            QScrollBar::handle:vertical {
                background: #aeb4ba;
                min-height: 24px;
                margin: 2px;
                border-radius: 3px;
            }

            QScrollBar::handle:vertical:hover {
                background: #969da4;
            }

            QScrollBar::add-line:vertical,
            QScrollBar::sub-line:vertical {
                height: 0;
            }
            """
        )

        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        preset_label = QLabel("Preset campi")
        layout.addWidget(preset_label)

        preset_row = QHBoxLayout()

        preset_combo = QComboBox()
        preset_combo.addItem("<Nuovo preset>")
        preset_combo.addItems(preset_names)

        btn_delete_preset = QPushButton("Elimina preset")
        btn_delete_preset.setToolTip("Elimina il preset selezionato")
        btn_delete_preset.setFixedWidth(110)
        btn_delete_preset.setEnabled(False)

        preset_row.addWidget(preset_combo, 1)
        preset_row.addWidget(btn_delete_preset)
        layout.addLayout(preset_row)

        fields_label = QLabel(
            "Campi da esportare — trascinare gli elementi per cambiare "
            "l'ordine delle colonne nel file Excel"
        )
        layout.addWidget(fields_label)

        list_widget = QListWidget()
        list_widget.setDragDropMode(QListWidget.InternalMove)
        list_widget.setDefaultDropAction(Qt.MoveAction)
        list_widget.setSelectionMode(QListWidget.SingleSelection)
        list_widget.setAlternatingRowColors(True)
        layout.addWidget(list_widget, 1)

        sort_label = QLabel(
            "Ordinamento righe — trascinare per cambiare priorità; "
            "doppio clic per invertire l'ordinamento"
        )
        layout.addWidget(sort_label)

        sort_widget = QListWidget()
        sort_widget.setDragDropMode(QListWidget.InternalMove)
        sort_widget.setDefaultDropAction(Qt.MoveAction)
        sort_widget.setSelectionMode(QListWidget.SingleSelection)
        sort_widget.setAlternatingRowColors(True)
        sort_widget.setMaximumHeight(135)
        layout.addWidget(sort_widget)

        sort_buttons_layout = QHBoxLayout()
        btn_add_sort = QPushButton("Aggiungi all'ordinamento")
        btn_remove_sort = QPushButton("Rimuovi dall'ordinamento")
        btn_clear_sort = QPushButton("Azzera ordinamento")

        sort_buttons_layout.addWidget(btn_add_sort)
        sort_buttons_layout.addWidget(btn_remove_sort)
        sort_buttons_layout.addWidget(btn_clear_sort)
        sort_buttons_layout.addStretch()
        layout.addLayout(sort_buttons_layout)

        # --------------------------------------------------
        # CAMPI E PRESET
        # --------------------------------------------------
        def current_order():
            return [
                list_widget.item(index).data(Qt.UserRole)
                for index in range(list_widget.count())
            ]

        def selected_fields():
            return [
                list_widget.item(index).data(Qt.UserRole)
                for index in range(list_widget.count())
                if list_widget.item(index).checkState() == Qt.Checked
            ]

        SORT_DIRECTION_ROLE = Qt.UserRole + 1

        def sorting_rules():
            rules = []

            for index in range(sort_widget.count()):
                item = sort_widget.item(index)
                direction = item.data(SORT_DIRECTION_ROLE)

                if direction not in ("ASC", "DESC"):
                    direction = "ASC"

                rules.append(
                    {
                        "field": item.data(Qt.UserRole),
                        "direction": direction,
                    }
                )

            return rules

        def sorting_fields():
            return [rule["field"] for rule in sorting_rules()]

        def refresh_upper_field_labels():
            """
            Mostra anche nella lista superiore triangolo e priorità
            per i campi usati nell'ordinamento.
            """
            sorting_by_field = {
                rule["field"]: (index + 1, rule["direction"])
                for index, rule in enumerate(sorting_rules())
            }

            for index in range(list_widget.count()):
                item = list_widget.item(index)
                field_name = item.data(Qt.UserRole)
                sort_info = sorting_by_field.get(field_name)

                if sort_info is None:
                    item.setText(field_label(field_name))
                    continue

                priority, direction = sort_info
                arrow = "↑" if direction == "ASC" else "↓"
                item.setText(
                    f"{arrow} {priority}  {field_label(field_name)}"
                )

        def refresh_sort_items():
            for index in range(sort_widget.count()):
                item = sort_widget.item(index)
                field_name = item.data(Qt.UserRole)
                direction = item.data(SORT_DIRECTION_ROLE)

                if direction not in ("ASC", "DESC"):
                    direction = "ASC"
                    item.setData(SORT_DIRECTION_ROLE, direction)

                triangle = "▲" if direction == "ASC" else "▼"
                item.setText(
                    f"{triangle} {index + 1}  {field_label(field_name)}"
                )

            refresh_upper_field_labels()

        def load_sort_fields(saved_rules):
            sort_widget.clear()
            selected_set = set(selected_fields())
            added = set()

            for saved_rule in saved_rules or []:
                if isinstance(saved_rule, dict):
                    field_name = str(saved_rule.get("field", ""))
                    direction = str(
                        saved_rule.get("direction", "ASC")
                    ).upper()
                else:
                    field_name = str(saved_rule)
                    direction = "ASC"

                if direction not in ("ASC", "DESC"):
                    direction = "ASC"

                if (
                    field_name not in fields
                    or field_name not in selected_set
                    or field_name in added
                ):
                    continue

                item = QListWidgetItem()
                item.setData(Qt.UserRole, field_name)
                item.setData(SORT_DIRECTION_ROLE, direction)
                item.setFlags(
                    item.flags()
                    | Qt.ItemIsDragEnabled
                    | Qt.ItemIsDropEnabled
                )
                sort_widget.addItem(item)
                added.add(field_name)

            refresh_sort_items()

        def has_alias(field_name):
            field = fields[field_name]
            alias = field.alias().strip() if field.alias() else ""
            return bool(alias)

        def default_field_order():
            """
            Nuovo preset:
            - campi con alias nell'ordine originale del layer;
            - campi senza alias in fondo, ordinati alfabeticamente.
            """
            with_alias = [
                name for name in layer_field_names
                if has_alias(name)
            ]

            without_alias = sorted(
                [
                    name for name in layer_field_names
                    if not has_alias(name)
                ],
                key=str.casefold,
            )

            return with_alias + without_alias

        def normalized_order(saved_order):
            result = []

            if isinstance(saved_order, (list, tuple)):
                for field_name in saved_order:
                    field_name = str(field_name)
                    if field_name in fields and field_name not in result:
                        result.append(field_name)

            for field_name in layer_field_names:
                if field_name not in result:
                    result.append(field_name)

            return result

        def field_label(field_name):
            """
            Restituisce l'alias del campo.
            Se l'alias non è valorizzato, usa il nome tecnico del campo.
            """
            field = fields[field_name]
            alias = field.alias().strip() if field.alias() else ""
            return alias or field.name()

        def load_fields(field_order, checked=None):
            checked_set = set(checked or [])
            ordered_names = normalized_order(field_order)

            list_widget.clear()

            for field_name in ordered_names:
                field = fields[field_name]
                label = field_label(field_name)

                item = QListWidgetItem(label)
                item.setData(Qt.UserRole, field.name())
                item.setFlags(
                    item.flags()
                    | Qt.ItemIsUserCheckable
                    | Qt.ItemIsDragEnabled
                    | Qt.ItemIsDropEnabled
                )
                is_checked = field_name in checked_set
                item.setCheckState(
                    Qt.Checked if is_checked else Qt.Unchecked
                )
                font = QFont(item.font())
                font.setBold(is_checked)
                item.setFont(font)
                list_widget.addItem(item)

            refresh_upper_field_labels()

        def read_preset(preset_name):
            saved = settings.value(
                f"{base_key}/{preset_name}",
                None,
            )

            # Compatibilità con i preset della versione 1.0.
            if isinstance(saved, list):
                return {
                    "order": normalized_order(saved),
                    "selected": [name for name in saved if name in fields],
                    "sort": [],
                }

            if isinstance(saved, dict):
                saved_order = saved.get("order", layer_field_names)
                saved_selected = saved.get("selected", [])
                saved_sort = saved.get("sort", [])

                selected_valid = [
                    str(name)
                    for name in saved_selected
                    if str(name) in fields
                ]

                return {
                    "order": normalized_order(saved_order),
                    "selected": selected_valid,
                    "sort": [
                        (
                            {
                                "field": str(rule.get("field", "")),
                                "direction": (
                                    str(
                                        rule.get("direction", "ASC")
                                    ).upper()
                                    if str(
                                        rule.get("direction", "ASC")
                                    ).upper() in ("ASC", "DESC")
                                    else "ASC"
                                ),
                            }
                            if isinstance(rule, dict)
                            else {
                                "field": str(rule),
                                "direction": "ASC",
                            }
                        )
                        for rule in saved_sort
                        if (
                            (
                                str(rule.get("field", ""))
                                if isinstance(rule, dict)
                                else str(rule)
                            ) in fields
                            and (
                                str(rule.get("field", ""))
                                if isinstance(rule, dict)
                                else str(rule)
                            ) in selected_valid
                        )
                    ],
                }

            return {
                "order": layer_field_names,
                "selected": [],
                "sort": [],
            }

        def preset_changed():
            btn_delete_preset.setEnabled(
                preset_combo.currentIndex() > 0
            )

            if preset_combo.currentIndex() == 0:
                load_fields(default_field_order(), [])
                load_sort_fields([])
                return

            preset_data = read_preset(preset_combo.currentText())
            load_fields(
                preset_data["order"],
                preset_data["selected"],
            )
            load_sort_fields(preset_data["sort"])

        preset_combo.currentIndexChanged.connect(preset_changed)

        def update_item_bold(item):
            is_checked = item.checkState() == Qt.Checked
            font = QFont(item.font())
            font.setBold(is_checked)
            item.setFont(font)

            if not is_checked:
                field_name = item.data(Qt.UserRole)

                for index in range(sort_widget.count() - 1, -1, -1):
                    sort_item = sort_widget.item(index)

                    if sort_item.data(Qt.UserRole) == field_name:
                        sort_widget.takeItem(index)

                refresh_sort_items()

        list_widget.itemChanged.connect(update_item_bold)
        preset_changed()

        def add_selected_field_to_sort():
            item = list_widget.currentItem()

            if item is None:
                QMessageBox.information(
                    dialog,
                    "Ordinamento",
                    "Selezionare prima un campo nella lista.",
                )
                return

            if item.checkState() != Qt.Checked:
                QMessageBox.information(
                    dialog,
                    "Ordinamento",
                    "Il campo deve essere selezionato per l'esportazione.",
                )
                return

            field_name = item.data(Qt.UserRole)

            if field_name in sorting_fields():
                return

            sort_item = QListWidgetItem()
            sort_item.setData(Qt.UserRole, field_name)
            sort_item.setData(SORT_DIRECTION_ROLE, "ASC")
            sort_item.setFlags(
                sort_item.flags()
                | Qt.ItemIsDragEnabled
                | Qt.ItemIsDropEnabled
            )
            sort_widget.addItem(sort_item)
            refresh_sort_items()

        def remove_selected_sort_field():
            row = sort_widget.currentRow()

            if row >= 0:
                sort_widget.takeItem(row)
                refresh_sort_items()

        def clear_sorting():
            sort_widget.clear()
            refresh_upper_field_labels()

        def toggle_sort_direction(item):
            current = item.data(SORT_DIRECTION_ROLE)
            item.setData(
                SORT_DIRECTION_ROLE,
                "DESC" if current == "ASC" else "ASC",
            )
            refresh_sort_items()

        btn_add_sort.clicked.connect(add_selected_field_to_sort)
        btn_remove_sort.clicked.connect(remove_selected_sort_field)
        btn_clear_sort.clicked.connect(clear_sorting)
        list_widget.itemDoubleClicked.connect(
            lambda _item: add_selected_field_to_sort()
        )
        sort_widget.itemDoubleClicked.connect(toggle_sort_direction)
        sort_widget.model().rowsMoved.connect(
            lambda *_args: refresh_sort_items()
        )

        # --------------------------------------------------
        # PULSANTI
        # --------------------------------------------------
        buttons_layout = QHBoxLayout()

        btn_select_all = QPushButton("Seleziona tutti")
        btn_clear_all = QPushButton("Deseleziona tutti")
        btn_save = QPushButton("Salva preset")
        btn_export = QPushButton("Esporta")
        btn_export.setObjectName("exportButton")
        btn_export.setDefault(True)

        buttons_layout.addWidget(btn_select_all)
        buttons_layout.addWidget(btn_clear_all)
        buttons_layout.addStretch()
        buttons_layout.addWidget(btn_save)
        buttons_layout.addWidget(btn_export)
        layout.addLayout(buttons_layout)

        def select_all():
            for index in range(list_widget.count()):
                list_widget.item(index).setCheckState(Qt.Checked)

        def clear_all():
            for index in range(list_widget.count()):
                list_widget.item(index).setCheckState(Qt.Unchecked)

        btn_select_all.clicked.connect(select_all)
        btn_clear_all.clicked.connect(clear_all)

        # --------------------------------------------------
        # SALVA PRESET
        # --------------------------------------------------
        def save_preset():
            name, ok = QInputDialog.getText(
                dialog,
                "Salva preset",
                "Nome preset:",
            )

            name = name.strip()
            if not ok or not name:
                return

            selected = selected_fields()

            if not selected:
                QMessageBox.warning(
                    dialog,
                    "Nessun campo",
                    "Selezionare almeno un campo prima di salvare il preset.",
                )
                return

            if name in preset_names:
                answer = QMessageBox.question(
                    dialog,
                    "Sovrascrivere il preset?",
                    f'Il preset "{name}" esiste già.\nVuoi sostituirlo?',
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                )

                if answer != QMessageBox.Yes:
                    return
            else:
                preset_names.append(name)
                settings.setValue(f"{base_key}/names", preset_names)
                preset_combo.addItem(name)

            preset_data = {
                "order": current_order(),
                "selected": selected,
                "sort": sorting_rules(),
            }

            settings.setValue(
                f"{base_key}/{name}",
                preset_data,
            )
            preset_combo.setCurrentText(name)

            self.iface.messageBar().pushSuccess(
                "Preset salvato",
                f'Preset "{name}" salvato correttamente.',
            )

        btn_save.clicked.connect(save_preset)

        def delete_selected_preset():
            if preset_combo.currentIndex() <= 0:
                return

            name = preset_combo.currentText()

            answer = QMessageBox.question(
                dialog,
                "Eliminare il preset?",
                f'Eliminare definitivamente il preset "{name}"?',
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )

            if answer != QMessageBox.Yes:
                return

            settings.remove(f"{base_key}/{name}")

            if name in preset_names:
                preset_names.remove(name)

            settings.setValue(f"{base_key}/names", preset_names)

            index = preset_combo.findText(name)
            if index >= 0:
                preset_combo.removeItem(index)

            preset_combo.setCurrentIndex(0)

            self.iface.messageBar().pushSuccess(
                "Preset eliminato",
                f'Preset "{name}" eliminato correttamente.',
            )

        btn_delete_preset.clicked.connect(delete_selected_preset)

        # --------------------------------------------------
        # FORMATTAZIONE EXCEL
        # --------------------------------------------------
        def format_excel_file(
            file_path,
            exported_field_names,
            sort_rules,
        ):
            """
            Applica la formattazione al file temporaneo e chiude sempre
            esplicitamente il workbook, così il file definitivo non resta
            collegato al processo QGIS.
            """
            try:
                from openpyxl import load_workbook
                from openpyxl.styles import Alignment, Font
                from openpyxl.utils import get_column_letter
            except ImportError as exc:
                raise RuntimeError(
                    "La libreria openpyxl non è installata nel Python di QGIS."
                ) from exc

            workbook = None

            try:
                workbook = load_workbook(file_path)
                worksheet = workbook.active

                normal_font = Font(name="Calibri", size=11)
                header_font = Font(
                    name="Calibri",
                    size=11,
                    bold=True,
                )
                header_alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True,
                )

                # Alias nelle intestazioni e testo a capo.
                for column_index, field_name in enumerate(
                    exported_field_names,
                    start=1,
                ):
                    header_cell = worksheet.cell(
                        row=1,
                        column=column_index,
                        value=field_label(field_name),
                    )
                    header_cell.font = header_font
                    header_cell.alignment = header_alignment

                # Calibri per le celle dei dati.
                for row in worksheet.iter_rows(
                    min_row=2,
                    max_row=worksheet.max_row,
                ):
                    for cell in row:
                        cell.font = normal_font

                worksheet.freeze_panes = "A2"

                # Nessun filtro automatico.
                worksheet.auto_filter.ref = None

                def normalized_sort_value(value):
                    """
                    Chiave di ordinamento robusta, simile all'opzione Excel
                    "ordina i valori che hanno l'aspetto di un numero come numeri".

                    Le conversioni sono usate soltanto per l'ordinamento:
                    il contenuto delle celle non viene modificato.
                    """
                    if value is None:
                        return (1, 9, "")

                    if isinstance(value, str):
                        text_value = value.strip()

                        if text_value == "":
                            return (1, 9, "")

                        normalized = text_value.replace(" ", "")

                        # Formati riconosciuti:
                        # 1.234,56 -> 1234.56
                        # 1,234.56 -> 1234.56
                        # 1234,56  -> 1234.56
                        if "," in normalized and "." in normalized:
                            if normalized.rfind(",") > normalized.rfind("."):
                                normalized = (
                                    normalized.replace(".", "")
                                    .replace(",", ".")
                                )
                            else:
                                normalized = normalized.replace(",", "")
                        elif "," in normalized:
                            normalized = normalized.replace(",", ".")

                        if re.fullmatch(
                            r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)",
                            normalized,
                        ):
                            try:
                                number_value = float(normalized)

                                if number_value.is_integer():
                                    return (0, 0, int(number_value))

                                return (0, 1, number_value)
                            except (ValueError, OverflowError):
                                pass

                        return (0, 4, text_value.casefold())

                    if isinstance(value, bool):
                        return (0, 0, int(value))

                    if isinstance(value, int):
                        return (0, 0, value)

                    if isinstance(value, float):
                        return (0, 1, value)

                    if isinstance(
                        value,
                        (datetime.datetime, datetime.date, datetime.time),
                    ):
                        return (0, 2, value.isoformat())

                    return (0, 4, str(value).casefold())

                valid_sort_rules = []

                for rule in sort_rules:
                    if isinstance(rule, dict):
                        field_name = str(rule.get("field", ""))
                        direction = str(
                            rule.get("direction", "ASC")
                        ).upper()
                    else:
                        field_name = str(rule)
                        direction = "ASC"

                    if (
                        field_name in exported_field_names
                        and direction in ("ASC", "DESC")
                    ):
                        valid_sort_rules.append(
                            {
                                "field": field_name,
                                "direction": direction,
                            }
                        )

                if valid_sort_rules and worksheet.max_row > 2:
                    column_by_field = {
                        field_name: index
                        for index, field_name in enumerate(
                            exported_field_names,
                            start=1,
                        )
                    }

                    rows = [
                        [cell.value for cell in row]
                        for row in worksheet.iter_rows(
                            min_row=2,
                            max_row=worksheet.max_row,
                            max_col=worksheet.max_column,
                        )
                    ]

                    for rule in reversed(valid_sort_rules):
                        field_name = rule["field"]
                        reverse_order = rule["direction"] == "DESC"
                        column_index = column_by_field[field_name] - 1

                        non_empty_rows = []
                        empty_rows = []

                        for row_values in rows:
                            key_value = normalized_sort_value(
                                row_values[column_index]
                            )

                            if key_value[0] == 1:
                                empty_rows.append(row_values)
                            else:
                                non_empty_rows.append(row_values)

                        non_empty_rows.sort(
                            key=lambda row_values: normalized_sort_value(
                                row_values[column_index]
                            ),
                            reverse=reverse_order,
                        )

                        rows = non_empty_rows + empty_rows

                    for row_index, row_values in enumerate(rows, start=2):
                        for column_index, value in enumerate(
                            row_values,
                            start=1,
                        ):
                            worksheet.cell(
                                row=row_index,
                                column=column_index,
                                value=value,
                            )

                def wrap_header_text(value, available_width):
                    """
                    Inserisce ritorni a capo soltanto tra parole intere.
                    Le parole più lunghe della larghezza disponibile non
                    vengono spezzate.
                    """
                    words = str(value).split()

                    if not words:
                        return "", 1

                    lines = []
                    current_line = words[0]

                    for word in words[1:]:
                        candidate = f"{current_line} {word}"

                        if len(candidate) <= available_width:
                            current_line = candidate
                        else:
                            lines.append(current_line)
                            current_line = word

                    lines.append(current_line)

                    return "\n".join(lines), len(lines)

                max_header_lines = 1

                # Colonne compatte:
                # - larghezza basata sui dati;
                # - massimo ordinario di 25 caratteri;
                # - nessuna parola dell'intestazione viene spezzata.
                for column_cells in worksheet.iter_cols():
                    column_index = column_cells[0].column
                    column_letter = get_column_letter(column_index)
                    header_cell = worksheet.cell(
                        row=1,
                        column=column_index,
                    )
                    header_text = str(header_cell.value or "")

                    max_data_length = 0

                    for cell in column_cells[1:]:
                        if cell.value is None:
                            continue

                        max_data_length = max(
                            max_data_length,
                            len(str(cell.value)),
                        )

                    header_words = header_text.split()
                    longest_header_word = max(
                        (len(word) for word in header_words),
                        default=0,
                    )

                    # La larghezza ordinaria non supera 25 caratteri.
                    # Se una singola parola è più lunga, la colonna viene
                    # allargata abbastanza da contenerla interamente.
                    column_width = max(
                        min(max(max_data_length + 2, 10), 25),
                        longest_header_word + 2,
                    )

                    worksheet.column_dimensions[column_letter].width = (
                        column_width
                    )

                    wrapped_header, line_count = wrap_header_text(
                        header_text,
                        max(int(column_width) - 2, 1),
                    )

                    header_cell.value = wrapped_header
                    header_cell.alignment = header_alignment
                    max_header_lines = max(
                        max_header_lines,
                        line_count,
                    )

                # Altezza adattata al numero massimo di righe richiesto
                # dalle intestazioni.
                worksheet.row_dimensions[1].height = (
                    15 * max_header_lines + 4
                )

                workbook.save(file_path)

            finally:
                if workbook is not None:
                    workbook.close()

        # --------------------------------------------------
        # EXPORT
        # --------------------------------------------------
        def do_export():
            fields_to_export = selected_fields()
            sort_rules_to_apply = [
                rule
                for rule in sorting_rules()
                if rule["field"] in fields_to_export
            ]

            if not fields_to_export:
                QMessageBox.warning(
                    dialog,
                    "Nessun campo",
                    "Selezionare almeno un campo da esportare.",
                )
                return

            last_dir = settings.value(
                "export_excel/last_dir",
                os.path.expanduser("~"),
            )

            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
            default_name = f"exportQGis{timestamp}.xlsx"

            final_path, _ = QFileDialog.getSaveFileName(
                dialog,
                "Salva Excel",
                os.path.join(last_dir, default_name),
                "File Excel (*.xlsx)",
            )

            if not final_path:
                return

            if not final_path.lower().endswith(".xlsx"):
                final_path += ".xlsx"

            settings.setValue(
                "export_excel/last_dir",
                os.path.dirname(final_path),
            )

            temporary_path = None

            try:
                with tempfile.NamedTemporaryFile(
                    delete=False,
                    suffix=".xlsx",
                ) as temporary_file:
                    temporary_path = temporary_file.name

                options = QgsVectorFileWriter.SaveVectorOptions()
                options.driverName = "XLSX"
                options.onlySelectedFeatures = True
                options.includeGeometry = False
                options.attributes = [
                    layer.fields().indexFromName(field_name)
                    for field_name in fields_to_export
                    if layer.fields().indexFromName(field_name) >= 0
                ]

                result = QgsVectorFileWriter.writeAsVectorFormatV2(
                    layer,
                    temporary_path,
                    QgsProject.instance().transformContext(),
                    options,
                )

                if isinstance(result, tuple):
                    error_code = result[0]
                    error_message = result[1] if len(result) > 1 else ""
                else:
                    error_code = result
                    error_message = ""

                if error_code != QgsVectorFileWriter.NoError:
                    raise RuntimeError(
                        error_message
                        or "Errore non specificato durante l'esportazione."
                    )

                # Rilascia eventuali risorse del writer QGIS prima
                # di riaprire il file temporaneo con openpyxl.
                del result
                gc.collect()

                try:
                    format_excel_file(
                        temporary_path,
                        fields_to_export,
                        sort_rules_to_apply,
                    )
                except RuntimeError as exc:
                    QMessageBox.warning(
                        dialog,
                        "File creato senza formattazione",
                        f"{exc}\n\nIl file Excel è stato comunque creato "
                        "correttamente, ma senza la formattazione Calibri.",
                    )
                except Exception as exc:
                    QMessageBox.warning(
                        dialog,
                        "Formattazione non completata",
                        "Il file Excel è stato creato, ma non è stato possibile "
                        f"applicare tutta la formattazione:\n\n{exc}",
                    )

                # Solo ora viene creato il file definitivo, già completamente
                # chiuso e indipendente dal processo QGIS.
                shutil.copyfile(temporary_path, final_path)

                self.iface.messageBar().pushSuccess(
                    "Esportazione completata",
                    f"Excel creato correttamente "
                    f"({len(fields_to_export)} campi, "
                    f"{layer.selectedFeatureCount()} feature).",
                )
                dialog.accept()

            except Exception as exc:
                self.iface.messageBar().pushCritical(
                    "Errore",
                    f"Esportazione XLSX fallita: {exc}",
                )
                QMessageBox.critical(
                    dialog,
                    "Errore di esportazione",
                    f"Non è stato possibile creare il file Excel:\n\n{exc}",
                )

            finally:
                if temporary_path and os.path.exists(temporary_path):
                    try:
                        os.remove(temporary_path)
                    except OSError:
                        pass

        btn_export.clicked.connect(do_export)
        dialog.exec()
