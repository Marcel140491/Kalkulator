import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime, timedelta
from pathlib import Path
import openpyxl


# =========================================================
# Konfiguration / Kostensätze
# =========================================================
TEST_RIG_DAY_RATE = 1000.0         # Beispielwert anpassen
TRO_DAY_RATE = 800.0               # Beispielwert anpassen
MECHANIC_DAY_RATE = 600.0          # Beispielwert anpassen
EVALUATION_DAYS = 1.0              # laut Tabelle aktuell 1


# =========================================================
# Hilfsfunktionen
# =========================================================
def parse_float(value):
    if value is None or value == "":
        return 0.0
    try:
        value = str(value).replace(",", ".").replace("€", "").strip()
        return float(value)
    except:
        return 0.0


def parse_date(value):
    if isinstance(value, datetime):
        return value.date()

    if not value:
        return None

    value = str(value).strip()

    formats = ["%Y-%m-%d", "%d.%m.%Y", "%d-%m-%Y"]
    for fmt in formats:
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            pass
    return None


def networkdays(start_date, end_date):
    """Einfaches Pendant zu Excel NETTOARBEITSTAGE ohne Feiertage."""
    if not start_date or not end_date:
        return 0

    if end_date < start_date:
        start_date, end_date = end_date, start_date

    days = 0
    current = start_date
    while current <= end_date:
        if current.weekday() < 5:  # Mo-Fr
            days += 1
        current += timedelta(days=1)
    return days


# =========================================================
# Aufwandstabellen aus deinen Screenshots
# =========================================================

# Test bench assembly: (assembly_type, project_difficulty)
ASSEMBLY_DATA = {
    ("Initial assembly", "simple"): {
        "test_rig": 5.0,
        "tro": 1.25,
        "mechanic": 5.0,
    },
    ("Initial assembly", "complex"): {
        "test_rig": 10.0,
        "tro": 2.5,
        "mechanic": 10.0,
    },
    ("Reassembly", "simple"): {
        "test_rig": 2.5,
        "tro": 0.625,
        "mechanic": 2.5,
    },
    ("Reassembly", "complex"): {
        "test_rig": 7.5,
        "tro": 1.875,
        "mechanic": 7.5,
    },
}

# Commissioning: commissioning_level
COMMISSIONING_DATA = {
    "simple": {
        "test_rig": 1.5,
        "tro": 1.5,
        "mechanic": 0.375,
    },
    "medium": {
        "test_rig": 5.0,
        "tro": 5.0,
        "mechanic": 1.25,
    },
    "complex": {
        "test_rig": 15.0,
        "tro": 15.0,
        "mechanic": 3.75,
    },
}

# Test execution: execution_type
EXECUTION_DATA = {
    "functional-integrational": {
        "test_rig_factor": 1.0,
        "tro_factor": 1.0,
        "mechanic_factor": 0.15,
    },
    "functional / integration": {
        "test_rig_factor": 1.0,
        "tro_factor": 1.0,
        "mechanic_factor": 0.15,
    },
    "endurance": {
        "test_rig_factor": 1.0,
        "tro_factor": 0.25,
        "mechanic_factor": 0.15,
    },
}


class EPTKalkulatorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("EPT Kalkulator")
        self.root.geometry("1000x800")

        self.excel_path = Path(
            r"c:\Users\MULLEMAR\OneDrive - Schaeffler\Desktop\Visual Studio Code\python_übungen\Kalkulator\EPT_Kalkulator.xlsx"
        )

        self.data = {}
        self.widgets = {}

        self.load_data_sheet()

        self.dropdowns = {
            6: ("Choose location", self.get_locations),
            7: ("Test Rig Type", self.get_test_rig_types),
            8: ("Test Rig", self.get_test_rigs),
            12: ("Test bench assembly", ["Initial assembly", "Reassembly"]),
            13: ("project difficulty", ["simple", "complex"]),
            14: ("Commisioning", ["simple", "medium", "complex"]),
            15: ("Test execution", ["functional-integrational", "endurance"]),
        }

        self.input_fields = {
            3: "Project Name",
            4: "Name of Test Request",
            5: "Offer-ID",
            9: "test length - start date",
            10: "end date",
            17: "DUT adaptation available",
            18: "material",
            19: "external services",
            20: "add. Equipment (GVPi)",
            21: "Buffer on time",
        }

        self.output_fields = {
            11: "charged test execution (days)",
            16: "Evaluation (1 day)",
            22: "Test Rig Costs",
            23: "Personnel Costs EPT",
            24: "secondary costs",
            25: "sum",
        }

        self.create_widgets()
        self.load_data()
        self.calculate_outputs()

    # --------------------------------------------------
    # Excel data sheet laden
    # --------------------------------------------------
    def load_data_sheet(self):
        self.locations = []
        self.location_map = {}
        self.equipment_map = {}

        try:
            workbook = openpyxl.load_workbook(self.excel_path, data_only=False)
            sheet = workbook["data"]

            for row in range(3, sheet.max_row + 1):
                location = sheet.cell(row, 1).value
                equipment_type = sheet.cell(row, 2).value
                equipment_name = sheet.cell(row, 3).value

                if location and equipment_type and equipment_name:
                    if location not in self.locations:
                        self.locations.append(location)

                    self.location_map.setdefault(location, [])
                    if equipment_type not in self.location_map[location]:
                        self.location_map[location].append(equipment_type)

                    key = (location, equipment_type)
                    self.equipment_map.setdefault(key, [])
                    if equipment_name not in self.equipment_map[key]:
                        self.equipment_map[key].append(equipment_name)

            self.locations.sort()
            workbook.close()

        except Exception as e:
            messagebox.showerror("Fehler", f"Fehler beim Laden des data-Sheets:\n{e}")

    def get_locations(self):
        return sorted(self.locations)

    def get_test_rig_types(self):
        try:
            location = self.data[6].get()
            return sorted(self.location_map.get(location, []))
        except:
            return []

    def get_test_rigs(self):
        try:
            location = self.data[6].get()
            rig_type = self.data[7].get()
            return sorted(self.equipment_map.get((location, rig_type), []))
        except:
            return []

    # --------------------------------------------------
    # GUI
    # --------------------------------------------------
    def create_widgets(self):
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        canvas = tk.Canvas(main_frame, bg="white")
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        title_label = ttk.Label(
            scrollable_frame,
            text="EPT Kalkulator - Eingabemaske",
            font=("Arial", 14, "bold")
        )
        title_label.pack(pady=10)

        ttk.Separator(scrollable_frame, orient="horizontal").pack(fill="x", pady=5)

        input_frame = ttk.LabelFrame(scrollable_frame, text="Eingabeparameter", padding=15)
        input_frame.pack(fill="x", padx=5, pady=5)

        all_input_rows = {
            3: "Project Name",
            4: "Name of Test Request",
            5: "Offer-ID",
            6: "Choose location",
            7: "Test Rig Type",
            8: "Test Rig",
            9: "test length - start date",
            10: "end date",
            12: "Test bench assembly",
            13: "project difficulty",
            14: "Commisioning",
            15: "Test execution",
            17: "DUT adaptation available",
            18: "material",
            19: "external services",
            20: "add. Equipment (GVPi)",
            21: "Buffer on time",
        }

        col = 0
        grid_row = 0

        for row_num in sorted(all_input_rows.keys()):
            label_text = all_input_rows[row_num]

            if row_num in self.dropdowns:
                self._create_dropdown_field(input_frame, row_num, label_text, col, grid_row)
            else:
                self._create_input_field(input_frame, row_num, label_text, col, grid_row)

            col += 2
            if col >= 4:
                col = 0
                grid_row += 1

        ttk.Separator(scrollable_frame, orient="horizontal").pack(fill="x", pady=10)

        output_frame = ttk.LabelFrame(scrollable_frame, text="Berechnungen & Ergebnisse", padding=15)
        output_frame.pack(fill="x", padx=5, pady=5)

        col = 0
        grid_row = 0

        for row_num in sorted(self.output_fields.keys()):
            self._create_output_field(output_frame, row_num, self.output_fields[row_num], col, grid_row)
            col += 2
            if col >= 4:
                col = 0
                grid_row += 1

        ttk.Separator(scrollable_frame, orient="horizontal").pack(fill="x", pady=10)

        button_frame = ttk.Frame(scrollable_frame)
        button_frame.pack(fill="x", padx=5, pady=10)

        ttk.Button(button_frame, text="💾 Speichern", command=self.save_data).pack(side="left", padx=5)
        ttk.Button(button_frame, text="❌ Abbrechen", command=self.cancel).pack(side="left", padx=5)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def _create_dropdown_field(self, parent, row, label_text, col, grid_row):
        label = ttk.Label(parent, text=label_text, anchor="w")
        label.grid(row=grid_row, column=col, sticky="ew", padx=5, pady=5)

        var = tk.StringVar()

        if row == 6:
            options = self.get_locations()
        elif row == 7:
            options = self.get_test_rig_types()
        elif row == 8:
            options = self.get_test_rigs()
        else:
            options = self.dropdowns[row][1]

        combo = ttk.Combobox(parent, textvariable=var, values=options, state="readonly", width=30)
        if options:
            var.set(options[0])

        combo.grid(row=grid_row, column=col + 1, sticky="ew", padx=5, pady=5)

        def on_select(event=None):
            if row in [6, 7]:
                self.update_dependent_dropdowns(row)
            self.calculate_outputs()

        combo.bind("<<ComboboxSelected>>", on_select)

        self.data[row] = var
        self.widgets.setdefault(row, {})
        self.widgets[row]["combo"] = combo

    def _create_input_field(self, parent, row, label_text, col, grid_row):
        label = ttk.Label(parent, text=label_text, anchor="w")
        label.grid(row=grid_row, column=col, sticky="ew", padx=5, pady=5)

        entry = ttk.Entry(parent, width=30)
        entry.grid(row=grid_row, column=col + 1, sticky="ew", padx=5, pady=5)
        entry.bind("<KeyRelease>", lambda e: self.calculate_outputs())

        self.data[row] = entry

    def _create_output_field(self, parent, row, label_text, col, grid_row):
        label = ttk.Label(parent, text=label_text, anchor="w")
        label.grid(row=grid_row, column=col, sticky="ew", padx=5, pady=5)

        output = ttk.Label(parent, text="", anchor="w", relief="sunken", foreground="blue")
        output.grid(row=grid_row, column=col + 1, sticky="ew", padx=5, pady=5)

        self.widgets.setdefault(row, {})
        self.widgets[row]["output"] = output

    def update_dependent_dropdowns(self, source_row):
        if source_row == 6:
            values = self.get_test_rig_types()
            self.widgets[7]["combo"]["values"] = values
            self.data[7].set(values[0] if values else "")
            self.update_dependent_dropdowns(7)

        elif source_row == 7:
            values = self.get_test_rigs()
            self.widgets[8]["combo"]["values"] = values
            self.data[8].set(values[0] if values else "")

    # --------------------------------------------------
    # Daten laden/speichern
    # --------------------------------------------------
    def load_data(self):
        try:
            workbook = openpyxl.load_workbook(self.excel_path, data_only=True)
            worksheet = workbook["calculator"]

            for row in [6, 7, 8, 12, 13, 14, 15]:
                value = worksheet[f"E{row}"].value
                if row in self.data and value is not None:
                    self.data[row].set(str(value))

            self.update_dependent_dropdowns(6)
            self.update_dependent_dropdowns(7)

            for row in self.input_fields:
                value = worksheet[f"E{row}"].value
                self.data[row].delete(0, tk.END)
                if value is not None:
                    if isinstance(value, datetime):
                        value = value.strftime("%Y-%m-%d")
                    self.data[row].insert(0, str(value))

            workbook.close()

        except Exception as e:
            messagebox.showerror("Fehler", f"Fehler beim Laden:\n{e}")

    def save_data(self):
        try:
            workbook = openpyxl.load_workbook(self.excel_path)
            worksheet = workbook["calculator"]

            for row in [6, 7, 8, 12, 13, 14, 15]:
                worksheet[f"E{row}"] = self.data[row].get() if self.data[row].get() else None

            for row in self.input_fields:
                worksheet[f"E{row}"] = self.data[row].get() if self.data[row].get() else None

            # Python-berechnete Outputs auch zurückschreiben
            results = self.compute_results()
            worksheet["E11"] = results["charged_days"]
            worksheet["E16"] = results["evaluation_days"]
            worksheet["E22"] = results["test_rig_costs"]
            worksheet["E23"] = results["personnel_costs"]
            worksheet["E24"] = results["secondary_costs"]
            worksheet["E25"] = results["total_costs"]

            workbook.save(self.excel_path)
            workbook.close()

            messagebox.showinfo("Erfolg", "Daten erfolgreich gespeichert.")

        except Exception as e:
            messagebox.showerror("Fehler", f"Fehler beim Speichern:\n{e}")

    # --------------------------------------------------
    # Berechnung
    # --------------------------------------------------
    def compute_results(self):
        start_date = parse_date(self.data[9].get())
        end_date = parse_date(self.data[10].get())

        charged_days = networkdays(start_date, end_date)
        evaluation_days = EVALUATION_DAYS

        assembly_type = self.data[12].get()
        project_difficulty = self.data[13].get()
        commissioning = self.data[14].get()
        execution_type = self.data[15].get()

        assembly = ASSEMBLY_DATA.get(
            (assembly_type, project_difficulty),
            {"test_rig": 0.0, "tro": 0.0, "mechanic": 0.0},
        )

        comm = COMMISSIONING_DATA.get(
            commissioning,
            {"test_rig": 0.0, "tro": 0.0, "mechanic": 0.0},
        )

        execution = EXECUTION_DATA.get(
            execution_type,
            {"test_rig_factor": 0.0, "tro_factor": 0.0, "mechanic_factor": 0.0},
        )

        material = parse_float(self.data[18].get())
        external_services = parse_float(self.data[19].get())
        add_equipment = parse_float(self.data[20].get())
        buffer_raw = parse_float(self.data[21].get())

        # Buffer: 10 => 10%, 0.1 => 10%
        if buffer_raw > 1:
            buffer = buffer_raw / 100.0
        else:
            buffer = buffer_raw

        # Tage
        total_test_rig_days = (
            assembly["test_rig"]
            + comm["test_rig"]
            + (charged_days * execution["test_rig_factor"])
            + evaluation_days
        )

        total_tro_days = (
            assembly["tro"]
            + comm["tro"]
            + (charged_days * execution["tro_factor"])
            + evaluation_days
        )

        total_mechanic_days = (
            assembly["mechanic"]
            + comm["mechanic"]
            + (charged_days * execution["mechanic_factor"])
            + evaluation_days
        )

        # Kosten
        test_rig_costs = total_test_rig_days * TEST_RIG_DAY_RATE * (1 + buffer)

        personnel_costs = (
            (total_tro_days * TRO_DAY_RATE) +
            (total_mechanic_days * MECHANIC_DAY_RATE)
        ) * (1 + buffer)

        secondary_costs = material + external_services + add_equipment
        total_costs = test_rig_costs + personnel_costs + secondary_costs

        return {
            "charged_days": charged_days,
            "evaluation_days": evaluation_days,
            "test_rig_costs": test_rig_costs,
            "personnel_costs": personnel_costs,
            "secondary_costs": secondary_costs,
            "total_costs": total_costs,
        }

    def calculate_outputs(self):
        try:
            results = self.compute_results()

            self.widgets[11]["output"].config(text=f'{results["charged_days"]:.2f}')
            self.widgets[16]["output"].config(text=f'{results["evaluation_days"]:.2f}')
            self.widgets[22]["output"].config(text=f'{results["test_rig_costs"]:.2f} €')
            self.widgets[23]["output"].config(text=f'{results["personnel_costs"]:.2f} €')
            self.widgets[24]["output"].config(text=f'{results["secondary_costs"]:.2f} €')
            self.widgets[25]["output"].config(text=f'{results["total_costs"]:.2f} €')

        except Exception as e:
            print("calculate_outputs Fehler:", e)

    def cancel(self):
        self.root.quit()


if __name__ == "__main__":
    root = tk.Tk()
    app = EPTKalkulatorGUI(root)
    root.mainloop()