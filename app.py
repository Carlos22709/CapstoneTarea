from __future__ import annotations

import argparse
import csv
import json
import math
import random
import re
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from tkinter import BOTH, DISABLED, END, LEFT, NORMAL, RIGHT, X, filedialog, messagebox
import tkinter as tk
from tkinter import ttk


DEFAULT_EXCEL = r"D:\Descargas\Capstone 2026-2 - Grupo Prof. Ricardo.xlsx"

PROFILES = [
    ("desarrollador", "Desarrollador"),
    ("implementador", "Implementador"),
    ("clarificador", "Clarificador"),
    ("ideador", "Ideador"),
]

NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pkgrel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


@dataclass
class Person:
    name: str
    email: str
    row_number: int
    percentages: dict[str, float]
    yes_counts: dict[str, int]
    total_yes: int
    dominant_profiles: list[str]
    priority_profile: str
    grouping_profile: str = ""
    is_integrator: bool = False
    integrator_reason: str = ""

    @property
    def max_percentage(self) -> float:
        return max(self.percentages.values()) if self.percentages else 0.0

    @property
    def average_percentage(self) -> float:
        return sum(self.percentages.values()) / len(PROFILES) if self.percentages else 0.0


@dataclass
class AnalysisResult:
    people: list[Person]
    groups: list[list[Person]]
    warnings: list[str] = field(default_factory=list)


def normalize_text(value) -> str:
    text = "" if value is None else str(value)
    text = text.strip()
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return text.lower()


def is_yes(value) -> bool:
    text = normalize_text(value)
    if not text:
        return False
    return text in {"si", "s", "yes", "y", "true", "verdadero", "1", "x"}


def column_index(cell_ref: str) -> int:
    match = re.match(r"[A-Z]+", cell_ref)
    if not match:
        return 0
    index = 0
    for letter in match.group(0):
        index = index * 26 + (ord(letter) - ord("A") + 1)
    return index - 1


def read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    except KeyError:
        return []

    values = []
    for item in root.findall("main:si", NS):
        values.append("".join(t.text or "" for t in item.findall(".//main:t", NS)))
    return values


def workbook_sheets(zf: zipfile.ZipFile) -> list[tuple[str, str]]:
    workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    targets = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in rels.findall("pkgrel:Relationship", NS)
    }

    sheets = []
    for sheet in workbook.findall(".//main:sheet", NS):
        rid = sheet.attrib[f"{{{NS['rel']}}}id"]
        target = targets[rid].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        sheets.append((sheet.attrib["name"], target))
    return sheets


def cell_value(cell: ET.Element, shared_strings: list[str]) -> str:
    value = cell.find("main:v", NS)
    if value is None:
        inline = cell.find(".//main:t", NS)
        return inline.text if inline is not None else ""

    raw = value.text or ""
    cell_type = cell.attrib.get("t")
    if cell_type == "s":
        return shared_strings[int(raw)]
    if cell_type == "b":
        return "TRUE" if raw == "1" else "FALSE"
    return raw


def read_xlsx_rows(path: str, sheet_index: int = 0) -> list[list[str]]:
    with zipfile.ZipFile(path) as zf:
        shared = read_shared_strings(zf)
        sheets = workbook_sheets(zf)
        if not sheets:
            raise ValueError("El archivo no tiene hojas de calculo.")
        if sheet_index >= len(sheets):
            raise ValueError(f"No existe la hoja #{sheet_index + 1}.")

        _, sheet_path = sheets[sheet_index]
        root = ET.fromstring(zf.read(sheet_path))
        rows = []
        for row in root.findall(".//main:sheetData/main:row", NS):
            values = []
            for cell in row.findall("main:c", NS):
                idx = column_index(cell.attrib["r"])
                while len(values) <= idx:
                    values.append("")
                values[idx] = cell_value(cell, shared)
            rows.append(values)
        return rows


def find_column(headers: list[str], candidates: list[str]) -> int | None:
    normalized = [normalize_text(h) for h in headers]
    for candidate in candidates:
        needle = normalize_text(candidate)
        for idx, header in enumerate(normalized):
            if needle == header or needle in header:
                return idx
    return None


def classify_people(
    rows: list[list[str]],
    integrator_threshold: float,
    integrator_mode: str,
) -> tuple[list[Person], list[str]]:
    if not rows:
        raise ValueError("El Excel esta vacio.")

    headers = rows[0]
    warnings = []
    name_idx = find_column(headers, ["Nombre", "Name"])
    email_idx = find_column(headers, ["Correo electronico", "Email"])

    if name_idx is None:
        raise ValueError("No encontre una columna de nombre.")

    question_start = name_idx + 1
    question_count = len(PROFILES) * 8
    if len(headers) < question_start + question_count:
        raise ValueError(
            "No hay suficientes columnas de respuestas: necesito 32 preguntas "
            "despues de la columna Nombre."
        )

    people = []
    for row_number, row in enumerate(rows[1:], start=2):
        if not any(str(value).strip() for value in row):
            continue

        def get_cell(idx: int) -> str:
            return row[idx] if idx < len(row) else ""

        name = get_cell(name_idx).strip()
        if not name:
            name = f"Persona fila {row_number}"
        email = get_cell(email_idx).strip() if email_idx is not None else ""
        answers = [get_cell(i) for i in range(question_start, question_start + question_count)]

        percentages = {}
        yes_counts = {}
        for block, (profile_key, _) in enumerate(PROFILES):
            chunk = answers[block * 8 : (block + 1) * 8]
            yes_count = sum(1 for answer in chunk if is_yes(answer))
            yes_counts[profile_key] = yes_count
            percentages[profile_key] = round(yes_count / 8 * 100, 2)

        total_yes = sum(yes_counts.values())
        max_score = max(percentages.values())
        dominant_profiles = [
            profile_key
            for profile_key, score in percentages.items()
            if math.isclose(score, max_score)
        ]
        priority_profile = dominant_profiles[0]

        person = Person(
            name=name,
            email=email,
            row_number=row_number,
            percentages=percentages,
            yes_counts=yes_counts,
            total_yes=total_yes,
            dominant_profiles=dominant_profiles,
            priority_profile=priority_profile,
        )

        if integrator_mode == "all":
            person.is_integrator = all(
                percentages[profile_key] >= integrator_threshold
                for profile_key, _ in PROFILES
            )
            person.integrator_reason = (
                f"Los 4 perfiles estan en {integrator_threshold:.0f}% o mas"
            )
        else:
            person.is_integrator = person.average_percentage >= integrator_threshold
            person.integrator_reason = (
                f"Promedio total {person.average_percentage:.1f}% "
                f">= {integrator_threshold:.0f}%"
            )

        people.append(person)

    if len(people) != 20:
        warnings.append(
            f"Hay {len(people)} personas. El esquema pedido suma 20 "
            "(2 grupos de 4 y 4 grupos de 3); se ajustaran los tamanos si hace falta."
        )

    assign_grouping_profiles(people)
    return people, warnings


def profile_label(profile_key: str) -> str:
    return dict(PROFILES).get(profile_key, profile_key.title())


def profile_options_for(person: Person) -> list[str]:
    if person.is_integrator:
        threshold_profiles = [
            profile_key
            for profile_key, score in person.percentages.items()
            if score >= 50
        ]
        return threshold_profiles or person.dominant_profiles
    return person.dominant_profiles


def assign_grouping_profiles(people: list[Person]) -> None:
    if not people:
        return

    target = len(people) / len(PROFILES)
    counts = {profile_key: 0 for profile_key, _ in PROFILES}

    fixed_people = [
        person
        for person in people
        if len(person.dominant_profiles) == 1 and not person.is_integrator
    ]
    flexible_people = [person for person in people if person not in fixed_people]

    for person in fixed_people:
        person.grouping_profile = person.priority_profile
        counts[person.grouping_profile] += 1

    profile_order = {profile_key: idx for idx, (profile_key, _) in enumerate(PROFILES)}
    flexible_people.sort(
        key=lambda p: (
            -len(profile_options_for(p)),
            -p.max_percentage,
            normalize_text(p.name),
        )
    )

    for person in flexible_people:
        options = profile_options_for(person)
        best_profile = min(
            options,
            key=lambda profile_key: (
                counts[profile_key],
                -person.percentages[profile_key],
                profile_order.get(profile_key, 99),
            ),
        )
        person.grouping_profile = best_profile
        counts[best_profile] += 1


def desired_group_sizes(total_people: int) -> list[int]:
    if total_people == 20:
        return [4, 4, 3, 3, 3, 3]

    sizes = [0, 0, 0, 0, 0, 0]
    for idx in range(total_people):
        sizes[idx % 6] += 1
    return sorted(sizes, reverse=True)


def build_groups(people: list[Person], seed: int = 2026) -> list[list[Person]]:
    sizes = desired_group_sizes(len(people))
    rng = random.Random(seed)
    ordered = people[:]
    ordered.sort(key=lambda p: (p.grouping_profile, -p.max_percentage, p.name))

    best_groups = chunk_people(ordered, sizes)
    best_score = group_score(best_groups)

    for _ in range(2500):
        shuffled = people[:]
        rng.shuffle(shuffled)
        groups = chunk_people(shuffled, sizes)
        improve_groups(groups, rng, rounds=150)
        score = group_score(groups)
        if score < best_score:
            best_score = score
            best_groups = [group[:] for group in groups]
            if best_score == 0:
                break

    for group in best_groups:
        group.sort(key=lambda p: (p.grouping_profile, p.is_integrator, p.name))
    return best_groups


def chunk_people(people: list[Person], sizes: list[int]) -> list[list[Person]]:
    groups = []
    cursor = 0
    for size in sizes:
        groups.append(people[cursor : cursor + size])
        cursor += size
    return groups


def improve_groups(groups: list[list[Person]], rng: random.Random, rounds: int) -> None:
    if len(groups) < 2:
        return
    current_score = group_score(groups)
    for _ in range(rounds):
        g1, g2 = rng.sample(range(len(groups)), 2)
        if not groups[g1] or not groups[g2]:
            continue
        i = rng.randrange(len(groups[g1]))
        j = rng.randrange(len(groups[g2]))
        groups[g1][i], groups[g2][j] = groups[g2][j], groups[g1][i]
        new_score = group_score(groups)
        if new_score <= current_score:
            current_score = new_score
        else:
            groups[g1][i], groups[g2][j] = groups[g2][j], groups[g1][i]


def group_score(groups: list[list[Person]]) -> float:
    score = 0.0
    for group in groups:
        counts = {profile_key: 0 for profile_key, _ in PROFILES}
        integrators = 0
        for person in group:
            counts[person.grouping_profile] += 1
            if person.is_integrator:
                integrators += 1

        duplicates = sum(max(0, count - 1) for count in counts.values())
        missing = sum(1 for count in counts.values() if count == 0)
        score += duplicates * 20
        score += max(0, integrators - 1) * 6
        score += missing * 0.5

        if len(group) == 4:
            score += duplicates * 10
        if len(group) == 3 and len([c for c in counts.values() if c > 0]) < 3:
            score += 15
    return score


def analyze_excel(
    path: str,
    threshold: float = 50,
    integrator_mode: str = "all",
    seed: int = 2026,
) -> AnalysisResult:
    rows = read_xlsx_rows(path)
    people, warnings = classify_people(rows, threshold, integrator_mode)
    groups = build_groups(people, seed=seed)
    return AnalysisResult(people=people, groups=groups, warnings=warnings)


class CapstoneApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Capstone - Perfiles y Grupos")
        self.geometry("1180x760")
        self.minsize(980, 640)
        self.result: AnalysisResult | None = None

        self.excel_path = tk.StringVar(value=DEFAULT_EXCEL)
        self.threshold = tk.DoubleVar(value=50)
        self.integrator_mode = tk.StringVar(value="all")
        self.seed = tk.IntVar(value=2026)
        self.status = tk.StringVar(value="Carga el Excel para comenzar.")

        self.configure(bg="#f3f5f7")
        self.create_styles()
        self.build_layout()

    def create_styles(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame", background="#e6e6e6")
        style.configure("Panel.TFrame", background="#ffffff")
        style.configure("TLabel", background="#ffffff", foreground="#23345e")
        style.configure("Panel.TLabel", background="#ffffff", foreground="#23345e", font=("Segoe UI", 10, "bold"))
        style.configure("Title.TLabel", font=("Segoe UI", 20, "bold"), background="#e6e6e6")
        style.configure("Hint.TLabel", foreground="#23345e", background="#e6e6e6")
        style.configure(
            "Primary.TButton",
            font=("Segoe UI", 10, "bold"),
            foreground="#ffffff",      # Color del texto
            background="#2a317e",    # Color del botón
            padding=4,
            height=1,
            relief="flat",
            bd=0
        )

        style.configure(
            "Treeview",
            background="#ffffff",
            foreground="#2a317e",
            fieldbackground="#ffffff",
            rowheight=32,
            font=("Segoe UI", 10),
            borderwidth=0
        )

        style.map(
            "Treeview",
            background=[("selected", "#4b57b8")],
            foreground=[("selected", "white")]
        )

        style.configure(
            "Treeview.Heading",
            background="#2a317e",
            foreground="white",
            font=("Segoe UI", 10, "bold"),
            borderwidth=0,
            relief="flat"
        )

        style.map(
            "Treeview.Heading",
            background=[("active", "#3946a5")]
        )
        
        style.map("Primary.TButton", background=[("active", "#315fce")])
        style.configure(
            "Primary.TRadiobutton",
            background="#ffffff",
            foreground="#2a317e",
            font=("Segoe UI", 10),
        )
        style.configure(
            "Modern.TSpinbox",
            fieldbackground="white",
            foreground="#2a317e",
            background="#f0ebff",
            borderwidth=0,
            relief="flat",
            arrowsize=16,
            padding=5,
            font=("Segoe UI", 10)
        )
        style.configure(
            "Modern.TEntry",
            fieldbackground="white",
            foreground="#2a317e",
            borderwidth=0,
            relief="flat",
            padding=5,
            insertcolor="#2a317e",   # Color del cursor
            font=("Segoe UI", 10)
        )

        style.configure(
            "Horizontal.TScale",
            background="#f0ebff",
            troughcolor="#2a317e",
        )

        style.configure(
            "TNotebook",
            background="#E6E6E6",
            borderwidth=0,
            font=("Segoe UI", 10, "bold")
        )

        style.configure(
            "TNotebook.Tab",
            background="#FFFFFF",
            foreground="#2A317E",
            font=("Segoe UI", 10, "bold")
        )

        style.map(
            "TNotebook.Tab",
            background=[
                ("selected", "#2A317E"),
                ("active", "#FFFFFF")
            ],
            foreground=[
                ("selected", "white"),
                ("active", "#2A317E")
            ]
        )

    def build_layout(self) -> None:
        header = ttk.Frame(self, padding=(18, 16, 18, 8))
        header.pack(fill=X)
        ttk.Label(header, text="Capstone: perfiles y grupos", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Calcula porcentajes por perfil, detecta integradores y arma 6 grupos diversos.",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        body = ttk.Frame(self, padding=(18, 8, 18, 12))
        body.pack(fill=BOTH, expand=True)

        controls = ttk.Frame(body, style="Panel.TFrame", padding=16)
        controls.pack(side=LEFT, fill="y", padx=(0, 12))

        ttk.Label(controls, text="Archivo Excel", style="Panel.TLabel").pack(anchor="w")
        path_entry = ttk.Entry(controls, textvariable=self.excel_path, width=36, style="Modern.TEntry", font=("Segoe UI", 10))
        path_entry.pack(fill=X, pady=(6, 12))
        ttk.Button(controls, text="Buscar archivo", command=self.pick_file, style="Primary.TButton",).pack(fill=X, pady=(0, 14))

        ttk.Label(controls, text="Umbral integrador", style="Panel.TLabel").pack(anchor="w")
        ttk.Scale(
            controls,
            from_=0,
            to=100,
            variable=self.threshold,
            orient="horizontal",
            command=lambda _: self.update_threshold_label(),
            style="Horizontal.TScale",
        ).pack(fill=X, pady=(8, 8))
        self.threshold_label = ttk.Label(controls, text="50%", style="Panel.TLabel")
        self.threshold_label.pack(anchor="w")

        ttk.Label(controls, text="Criterio", style="Panel.TLabel").pack(anchor="w", pady=(14, 4))
        ttk.Radiobutton(
            controls,
            text="Los 4 perfiles superan el umbral",
            variable=self.integrator_mode,
            value="all",
            style="Primary.TRadiobutton"
        ).pack(anchor="w")
        ttk.Radiobutton(
            controls,
            text="El promedio total supera el umbral",
            variable=self.integrator_mode,
            value="average",
            style="Primary.TRadiobutton"
        ).pack(anchor="w")

        ttk.Label(controls, text="Semilla de grupos", style="Panel.TLabel").pack(fill="x", pady=(14, 8))
        ttk.Spinbox(controls, from_=1, to=9999, textvariable=self.seed, width=10, style="Modern.TSpinbox").pack(fill="x")

        ttk.Button(
            controls,
            text="Analizar y agrupar",
            style="Primary.TButton",
            command=self.run_analysis,
        ).pack(fill=X, pady=(18, 8))
        ttk.Button(controls, text="Exportar perfiles CSV", command=self.export_people, style="Primary.TButton",).pack(fill=X, pady=(4, 8))
        ttk.Button(controls, text="Exportar grupos CSV", command=self.export_groups, style="Primary.TButton",).pack(fill=X, pady=(4, 8))

        ttk.Label(
            controls,
            textvariable=self.status,
            style="Panel.TLabel",
            wraplength=260,
        ).pack(anchor="w", pady=(18, 8))

        content = ttk.Frame(body)
        content.pack(side=RIGHT, fill=BOTH, expand=True)

        self.tabs = ttk.Notebook(content)
        self.tabs.pack(fill=BOTH, expand=True)

        self.people_tab = ttk.Frame(self.tabs, padding=10)
        self.groups_tab = ttk.Frame(self.tabs, padding=10)
        self.integrators_tab = ttk.Frame(self.tabs, padding=10)
        self.tabs.add(self.people_tab, text="Output 1: Usuarios")
        self.tabs.add(self.groups_tab, text="Output 2: Grupos")
        self.tabs.add(self.integrators_tab, text="Integradores")

        self.build_people_table()
        self.build_groups_table()
        self.build_integrators_table()

    def build_people_table(self) -> None:
        columns = (
            "nombre",
            "correo",
            "desarrollador",
            "implementador",
            "clarificador",
            "ideador",
            "prioridad",
            "asignado",
            "integrador",
        )
        self.people_table = ttk.Treeview(self.people_tab, columns=columns, show="headings")
        headings = {
            "nombre": "Usuario",
            "correo": "Correo",
            "desarrollador": "Desarrollador",
            "implementador": "Implementador",
            "clarificador": "Clarificador",
            "ideador": "Ideador",
            "prioridad": "Prioridad",
            "asignado": "Tipo para grupo",
            "integrador": "Integrador",
        }
        widths = {
            "nombre": 220,
            "correo": 220,
            "desarrollador": 105,
            "implementador": 105,
            "clarificador": 105,
            "ideador": 90,
            "prioridad": 130,
            "asignado": 130,
            "integrador": 90,
        }
        for column in columns:
            self.people_table.heading(column, text=headings[column])
            self.people_table.column(column, width=widths[column], anchor="center")
        self.people_table.column("nombre", anchor="w")
        self.people_table.column("correo", anchor="w")
        self.people_table.pack(fill=BOTH, expand=True)

    def build_groups_table(self) -> None:
        columns = ("grupo", "usuario", "tipo", "detalle")
        self.groups_table = ttk.Treeview(self.groups_tab, columns=columns, show="headings")
        for column, title, width in [
            ("grupo", "Grupo", 80),
            ("usuario", "Usuario", 260),
            ("tipo", "Tipo dominante usado", 160),
            ("detalle", "Detalle", 420),
        ]:
            self.groups_table.heading(column, text=title)
            self.groups_table.column(column, width=width, anchor="w")
        self.groups_table.pack(fill=BOTH, expand=True)

    def build_integrators_table(self) -> None:
        columns = ("usuario", "promedio", "asignado", "detalle")
        self.integrators_table = ttk.Treeview(self.integrators_tab, columns=columns, show="headings")
        for column, title, width in [
            ("usuario", "Usuario", 260),
            ("promedio", "Promedio total", 120),
            ("asignado", "Tipo dominante para grupo", 190),
            ("detalle", "Motivo", 420),
        ]:
            self.integrators_table.heading(column, text=title)
            self.integrators_table.column(column, width=width, anchor="w")
        self.integrators_table.pack(fill=BOTH, expand=True)

    def update_threshold_label(self) -> None:
        self.threshold_label.configure(text=f"{self.threshold.get():.0f}%")

    def pick_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Selecciona el Excel",
            filetypes=[("Excel", "*.xlsx"), ("Todos los archivos", "*.*")],
        )
        if path:
            self.excel_path.set(path)

    def run_analysis(self) -> None:
        path = self.excel_path.get().strip()
        if not path:
            messagebox.showwarning("Falta archivo", "Selecciona un archivo Excel.")
            return

        try:
            self.status.set("Analizando respuestas...")
            self.update_idletasks()
            self.result = analyze_excel(
                path=path,
                threshold=self.threshold.get(),
                integrator_mode=self.integrator_mode.get(),
                seed=self.seed.get(),
            )
        except Exception as exc:
            self.status.set("No se pudo analizar el archivo.")
            messagebox.showerror("Error", str(exc))
            return

        self.fill_tables()
        warnings = " ".join(self.result.warnings)
        self.status.set(
            f"Listo: {len(self.result.people)} personas, "
            f"{sum(1 for p in self.result.people if p.is_integrator)} integradores. {warnings}"
        )

    def fill_tables(self) -> None:
        if not self.result:
            return
        for table in [self.people_table, self.groups_table, self.integrators_table]:
            table.delete(*table.get_children())

        for person in sorted(self.result.people, key=lambda p: normalize_text(p.name)):
            self.people_table.insert(
                "",
                END,
                values=(
                    person.name,
                    person.email,
                    fmt_pct(person.percentages["desarrollador"]),
                    fmt_pct(person.percentages["implementador"]),
                    fmt_pct(person.percentages["clarificador"]),
                    fmt_pct(person.percentages["ideador"]),
                    ", ".join(profile_label(p) for p in person.dominant_profiles),
                    profile_label(person.grouping_profile),
                    "Si" if person.is_integrator else "No",
                ),
            )

        for group_idx, group in enumerate(self.result.groups, start=1):
            for person in group:
                detail = (
                    f"Integrador; se agrupa como {profile_label(person.grouping_profile)}"
                    if person.is_integrator
                    else f"Prioridad: {', '.join(profile_label(p) for p in person.dominant_profiles)}"
                )
                self.groups_table.insert(
                    "",
                    END,
                    values=(
                        f"Grupo {group_idx}",
                        person.name,
                        profile_label(person.grouping_profile),
                        detail,
                    ),
                )

        for person in sorted(
            [p for p in self.result.people if p.is_integrator],
            key=lambda p: (-p.average_percentage, normalize_text(p.name)),
        ):
            detail_scores = " | ".join(
                f"{profile_label(profile)} {fmt_pct(person.percentages[profile])}"
                for profile, _ in PROFILES
            )
            self.integrators_table.insert(
                "",
                END,
                values=(
                    person.name,
                    fmt_pct(person.average_percentage),
                    profile_label(person.grouping_profile),
                    f"{person.integrator_reason}. {detail_scores}",
                ),
            )

    def export_people(self) -> None:
        if not self.result:
            messagebox.showinfo("Sin datos", "Primero analiza el Excel.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            title="Guardar perfiles",
        )
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(
                [
                    "Nombre",
                    "Correo",
                    "Desarrollador",
                    "Implementador",
                    "Clarificador",
                    "Ideador",
                    "Prioridad",
                    "Tipo para agrupacion",
                    "Integrador",
                ]
            )
            for person in self.result.people:
                writer.writerow(
                    [
                        person.name,
                        person.email,
                        person.percentages["desarrollador"],
                        person.percentages["implementador"],
                        person.percentages["clarificador"],
                        person.percentages["ideador"],
                        " / ".join(profile_label(p) for p in person.dominant_profiles),
                        profile_label(person.grouping_profile),
                        "Si" if person.is_integrator else "No",
                    ]
                )
        self.status.set(f"Perfiles exportados: {path}")

    def export_groups(self) -> None:
        if not self.result:
            messagebox.showinfo("Sin datos", "Primero analiza el Excel.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            title="Guardar grupos",
        )
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(["Grupo", "Nombre", "Tipo dominante usado", "Integrador"])
            for group_idx, group in enumerate(self.result.groups, start=1):
                for person in group:
                    writer.writerow(
                        [
                            group_idx,
                            person.name,
                            profile_label(person.grouping_profile),
                            "Si" if person.is_integrator else "No",
                        ]
                    )
        self.status.set(f"Grupos exportados: {path}")


def fmt_pct(value: float) -> str:
    return f"{value:.0f}%"


def print_cli(result: AnalysisResult) -> None:
    print("\nOUTPUT 1 - Usuarios y perfiles")
    print("-" * 110)
    for person in sorted(result.people, key=lambda p: normalize_text(p.name)):
        scores = ", ".join(
            f"{profile_label(profile)}={fmt_pct(person.percentages[profile])}"
            for profile, _ in PROFILES
        )
        integrator = " | INTEGRADOR" if person.is_integrator else ""
        print(
            f"{person.name}: {scores} | Prioridad: "
            f"{', '.join(profile_label(p) for p in person.dominant_profiles)} "
            f"| Tipo grupo: {profile_label(person.grouping_profile)}{integrator}"
        )

    print("\nOUTPUT 2 - Agrupacion")
    print("-" * 110)
    for idx, group in enumerate(result.groups, start=1):
        print(f"\nGrupo {idx} ({len(group)} personas)")
        for person in group:
            note = " - Integrador" if person.is_integrator else ""
            print(f"  - {person.name}: {profile_label(person.grouping_profile)}{note}")

    integrators = [person for person in result.people if person.is_integrator]
    if integrators:
        print("\nEspacio de integradores")
        print("-" * 110)
        for person in integrators:
            print(
                f"{person.name}: promedio {fmt_pct(person.average_percentage)}, "
                f"agrupado como {profile_label(person.grouping_profile)}"
            )

    if result.warnings:
        print("\nAdvertencias")
        for warning in result.warnings:
            print(f"- {warning}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Analiza perfiles Capstone y crea grupos.")
    parser.add_argument("--cli", action="store_true", help="Muestra resultados en consola.")
    parser.add_argument("excel", nargs="?", default=DEFAULT_EXCEL, help="Ruta del archivo .xlsx")
    parser.add_argument("--threshold", type=float, default=50, help="Umbral para integrador.")
    parser.add_argument(
        "--integrator-mode",
        choices=["all", "average"],
        default="all",
        help="'all' exige los 4 perfiles sobre el umbral; 'average' usa promedio total.",
    )
    parser.add_argument("--seed", type=int, default=2026, help="Semilla para la agrupacion.")
    args = parser.parse_args()

    if args.cli:
        result = analyze_excel(args.excel, args.threshold, args.integrator_mode, args.seed)
        print_cli(result)
        return 0

    app = CapstoneApp()
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())