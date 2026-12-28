import argparse
import csv
import json
import os
import platform
import random
import re
import shutil
import subprocess
import unicodedata
from html.parser import HTMLParser
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import column_index_from_string
from openpyxl.utils.cell import coordinate_from_string
from pypdf import PdfWriter, PdfReader

# Only import win32com on Windows
if platform.system() == "Windows":
    import win32com.client  # type: ignore


class _TableReader(HTMLParser):
    """Collects the rows of every table in an HTML page as plain text cells."""

    def __init__(self):
        super().__init__()
        self.tables: List[List[List[str]]] = []
        self._cell: Optional[List[str]] = None

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self.tables.append([])
        elif tag == "tr" and self.tables:
            self.tables[-1].append([])
        elif tag in ("td", "th") and self.tables and self.tables[-1]:
            self._cell = []

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self._cell is not None:
            self.tables[-1][-1].append(" ".join("".join(self._cell).split()))
            self._cell = None

    def handle_data(self, data):
        if self._cell is not None:
            self._cell.append(data)


class SeatingPlanGenerator:
    def __init__(self, config_file: str, input_file: str):
        """Initialize with path to master configuration file."""
        self.config_file = config_file
        self.input_file = input_file
        self._load_config()
        self._parse_input()
        self.generated_excel_files = []  # Track Excel files
        self.generated_pdf_files = []  # Track PDF files

    def _prepare_output_directory(
        self, output_directory: str, overwrite_output: bool = False, allow_prompt: bool = True
    ) -> Path:
        """Prepare output directory for writing generated files."""
        output_dir = Path(output_directory)

        while output_dir.exists():
            if overwrite_output:
                shutil.rmtree(output_dir)
                break

            if not allow_prompt:
                raise Exception(
                    f"Output directory {output_dir} already exists. "
                    "Enable overwrite_output to replace it."
                )

            if (
                input(
                    f"Output directory {output_dir} already exists. Do you want to overwrite it? (y/n): "
                ).lower()
                == "y"
            ):
                shutil.rmtree(output_dir)
                break
            output_dir = Path(input("Please enter a new output directory: "))

        output_dir.mkdir(parents=True, exist_ok=True)
        return output_dir

    def _load_config(self):
        """Load classroom configuration from JSON file."""
        try:
            with open(self.config_file, "r", encoding="utf-8") as f:
                config = json.load(f)
                self.classroom_configs = config["classroom-capacities"]
                self.seat_mappings = config["seat-mappings"]
        except FileNotFoundError:
            raise Exception(f"Configuration file {self.config_file} not found")
        except json.JSONDecodeError:
            raise Exception("Invalid JSON format in configuration file")
        except KeyError:
            raise Exception(
                "Configuration file must contain 'classroom-capacities' or 'seat-mappings' key"
            )

    def _parse_input(self):
        """Parse and validate all input data."""
        try:
            # Load input file
            with open(self.input_file, "r", encoding="utf-8") as f:
                input_data = json.load(f)

            # Parse available classrooms
            available_classrooms = input_data["available_classrooms"]
            if not isinstance(available_classrooms, (list, dict)):
                raise ValueError(
                    "available_classrooms must be either a list or a dictionary"
                )

            # Convert to consistent format and validate
            if isinstance(available_classrooms, dict):
                self.room_capacities = available_classrooms
                # Validate dictionary values are integers
                for room, capacity in available_classrooms.items():
                    if not isinstance(capacity, int) or capacity <= 0:
                        raise ValueError(
                            f"Invalid capacity for classroom {room}: must be a positive integer"
                        )
            else:
                self.room_capacities = {
                    room: self.classroom_configs[room] for room in available_classrooms
                }

            # Validate classrooms exist in configuration
            classroom_names = list(self.room_capacities.keys())
            invalid_rooms = set(classroom_names) - set(self.classroom_configs.keys())
            if invalid_rooms:
                raise Exception(f"Unknown classrooms in input: {invalid_rooms}")

            # Validate seat mappings
            missing_mappings = [
                room for room in classroom_names if room not in self.seat_mappings
            ]
            if missing_mappings:
                raise Exception(
                    f"Missing seat mappings for classrooms: {missing_mappings}"
                )

            empty_mappings = [
                room for room in classroom_names if not self.seat_mappings[room]
            ]
            if empty_mappings:
                raise Exception(f"Empty seat mappings for classrooms: {empty_mappings}")

            # Parse other input data
            self.student_file = input_data["student_ids_file"]
            # Optional: averages from a second file, matched by student ID
            # (Ninova's grade export has no names)
            self.grades_file = input_data.get("grades_file")
            # if it is not provided, use the current file's directory
            self.output_directory = input_data.get(
                "output_directory", os.path.dirname(os.path.abspath(__file__))
            )
            self.exam_name = input_data["exam_name"]

            # Parse cell parameters if provided, otherwise use default
            self.cell_params = input_data.get("cell_params", ["student_id", "name"])

            # Parse seating mode if provided, otherwise default to random
            self.seating_mode = input_data.get("seating_mode", "random")
            valid_modes = ("random", "avg_asc", "avg_desc", "id_asc")
            if self.seating_mode not in valid_modes:
                raise ValueError(
                    f"Invalid seating_mode: {self.seating_mode}. Valid modes are: {valid_modes}"
                )

            # Validate cell parameters
            valid_params = ["seat_number", "student_id", "name"]
            invalid_params = [
                param for param in self.cell_params if param not in valid_params
            ]
            if invalid_params:
                raise ValueError(
                    f"Invalid cell parameters: {invalid_params}. Valid parameters are: {valid_params}"
                )

        except FileNotFoundError:
            raise Exception("Input file input.json not found")
        except json.JSONDecodeError:
            raise Exception("Invalid JSON format in input file")
        except KeyError as e:
            raise Exception(f"Missing required key in input file: {e}")

    def _format_long_name(self, full_name: str) -> str:
        """Format long names to first name + middle initials + last name."""
        # If name is short enough, return as is
        if len(full_name) <= 16:
            return full_name

        # Split the name into parts
        parts = full_name.split()

        # If only two parts, return as is
        if len(parts) <= 2:
            return full_name

        # For names with more than 2 parts
        if len(parts) > 2:
            # Keep first and last names
            first_name = parts[0]
            last_name = parts[-1]
            # Initialize only the middle parts
            middle_names = parts[1:-1]
            middle_initials = " ".join(name[0] + "." for name in middle_names)
            formatted = f"{first_name} {middle_initials} {last_name}"

            # If still too long, try without spaces between initials
            if len(formatted) > 16:
                middle_initials = "".join(name[0] + "." for name in middle_names)
                formatted = f"{first_name} {middle_initials} {last_name}"

            return formatted

        return full_name

    @staticmethod
    def _normalize_header(text: object) -> str:
        s = str(text or "").strip().replace("İ", "i").replace("I", "ı").lower()
        s = "".join(
            ch for ch in unicodedata.normalize("NFD", s)
            if unicodedata.category(ch) != "Mn"
        )
        return s.replace("ı", "i")

    @staticmethod
    def _parse_average(raw: object) -> Optional[float]:
        if raw is None:
            return None
        if isinstance(raw, (int, float)):
            return float(raw)
        s = str(raw).strip()
        if not s or s in ("-", "—") or re.match(r"^(n/a|na|g|girmedi)$", s, re.I):
            return None
        try:
            return float(s.replace(",", "."))
        except ValueError:
            return None

    # Most specific first: a sheet may hold both a row-number column ("No")
    # and the student number ("Öğrenci No"). Ninova's grade export heads it
    # "Öğrenciler".
    ID_HEADERS = (
        "ogrenci no", "ogrenci numarasi", "ogrenciler", "okul no", "student id", "numara", "no", "id",
    )
    NAME_HEADERS = ("ad soyad", "adi soyadi", "ad-soyad", "isim", "name", "full name", "student name")
    FIRST_NAME_HEADERS = ("ad", "adi")
    SURNAME_HEADERS = ("soyad", "soyadi")
    AVG_HEADERS = ("ortalama", "genel ortalama", "ort", "ort.", "average", "avg")
    HEADER_SEARCH_ROWS = 20

    def _find_header(
        self, rows: List[List[object]]
    ) -> Optional[Tuple[int, int, List[int], int]]:
        """Find the header row: an ID column plus a name or average column.

        Looking for both lets title rows above it pass by. Returns (row, id
        column, name columns, average column or -1), or None. The name columns
        are empty when the table has no names.
        """
        for i, row in enumerate(rows[: self.HEADER_SEARCH_ROWS]):
            cells = [self._normalize_header("" if c is None else c) for c in row]

            def find(wanted):
                return next((cells.index(h) for h in wanted if h in cells), -1)

            id_col, name, avg = find(self.ID_HEADERS), find(self.NAME_HEADERS), find(self.AVG_HEADERS)
            first, last = find(self.FIRST_NAME_HEADERS), find(self.SURNAME_HEADERS)
            names = [name] if name != -1 else [first, last] if -1 not in (first, last) else []
            if id_col == -1 or (not names and avg == -1):
                continue
            # An unknown heading next to the ID is still the name if it holds
            # names; in Ninova's grade export that column is the first grade.
            if not names and self._holds_names(rows[i + 1 :], id_col + 1):
                names = [id_col + 1]
            return i, id_col, names, avg
        return None

    @staticmethod
    def _holds_names(rows: List[List[object]], col: int) -> bool:
        """True when most cells of a column are at least two words of letters."""
        named = [r for r in rows if col < len(r) and re.search(r"[^\W\d_]\s+[^\W\d_]", str(r[col] or ""))]
        return len(named) * 2 > len(rows)

    def _rows_to_student_records(
        self, rows: List[List[object]]
    ) -> List[Tuple[str, str, Optional[float]]]:
        """Read table rows the way the web app does (rowsToStudents in parse.js)."""
        header = self._find_header(rows)
        start, id_col, names, avg_col = header if header else (-1, 0, [1], -1)
        plain = avg_col == -1 and id_col == 0 and names[0] == 1  # names is set without avg

        students: List[Tuple[str, str, Optional[float]]] = []
        for row in rows[start + 1 :]:
            trimmed = [str(c if c is not None else "").strip() for c in row]

            def cell(col):
                return trimmed[col] if col < len(trimmed) else ""

            student_id = cell(id_col)
            name_cells = trimmed[1:] if plain else [cell(c) for c in names]
            full_name = " ".join(c for c in name_cells if c)
            if not student_id or not re.search(r"\d", student_id):
                continue
            if not full_name and names:
                continue
            avg = self._parse_average(cell(avg_col)) if avg_col != -1 else None
            students.append((student_id, self._format_long_name(full_name), avg))
        return students

    def _load_student_records(
        self, student_file: str
    ) -> List[Tuple[str, str, Optional[float]]]:
        """Load student IDs, formatted names, and optional averages.

        Reads .txt, .csv/.tsv, .xlsx and Ninova's grade export: an HTML page
        named .xls, without names.
        """
        path = Path(student_file)
        if not path.exists():
            raise Exception(f"Student ID file {student_file} not found")

        suffix = path.suffix.lower()
        try:
            if suffix == ".xls":
                content = path.read_bytes()
                if not content.lstrip(b"\xef\xbb\xbf \t\r\n").startswith(b"<"):
                    raise ValueError("old Excel .xls files are not supported, save it as .xlsx")
                reader = _TableReader()
                reader.feed(content.decode("utf-8-sig"))
                table = next((t for t in reader.tables if self._find_header(t)), None)
                if table is None:
                    raise ValueError("no table with student numbers found")
                return self._rows_to_student_records(table)

            if suffix == ".xlsx":
                wb = load_workbook(student_file, data_only=True, read_only=True)
                try:
                    ws = wb.active
                    rows = [list(r) for r in ws.iter_rows(values_only=True)]
                finally:
                    wb.close()
                return self._rows_to_student_records(rows)

            if suffix in (".csv", ".tsv"):
                with open(student_file, "r", encoding="utf-8-sig", newline="") as f:
                    content = f.read()
                first_line = content.splitlines()[0] if content.splitlines() else ""
                delim = next((d for d in (";", "\t", ",") if d in first_line), ",")
                rows = list(csv.reader(content.splitlines(), delimiter=delim))
                return self._rows_to_student_records(rows)

            with open(student_file, "r", encoding="utf-8") as f:
                students: List[Tuple[str, str, Optional[float]]] = []
                for line in f:
                    if line.strip():
                        student_id = line.strip().split()[0]
                        name_start = len(student_id)
                        nickname_start = line.rfind("(")
                        full_name = (
                            line[name_start:nickname_start].strip()
                            if nickname_start != -1
                            else line[name_start:].strip()
                        )
                        students.append((student_id, self._format_long_name(full_name), None))
                return students
        except Exception as e:
            raise Exception(f"Error reading student ID file: {str(e)}")

    def _load_student_ids(self, student_file: str) -> List[Tuple[str, str]]:
        """Load student IDs and names from file."""
        return [(sid, name) for sid, name, _ in self._load_student_records(student_file)]

    def _add_averages(
        self, records: List[Tuple[str, str, Optional[float]]], grades_file: str
    ) -> List[Tuple[str, str, Optional[float]]]:
        """Take the averages from grades_file for the same student IDs."""
        averages = {sid: avg for sid, _, avg in self._load_student_records(grades_file)}
        matched = sum(1 for sid, _, _ in records if sid in averages)
        if not matched:
            raise ValueError(f"No student ID in {grades_file} matches {self.student_file}")
        print(f"Averages found for {matched} of {len(records)} students")
        return [(sid, name, averages.get(sid, avg)) for sid, name, avg in records]

    @staticmethod
    def _seat_sort_key(cell_ref: str) -> Tuple[int, int]:
        col_str, row_num = coordinate_from_string(cell_ref)
        return (row_num, column_index_from_string(col_str))

    def generate_seating_plan(
        self,
    ) -> Tuple[Dict[str, Dict[str, Tuple[str, str]]], str]:
        """Generate seating plan based on input specifications."""
        # Load student data
        records = self._load_student_records(self.student_file)
        if self.grades_file:
            records = self._add_averages(records, self.grades_file)

        mode = getattr(self, "seating_mode", "random")
        if mode in ("avg_asc", "avg_desc") and not any(r[2] is not None for r in records):
            raise ValueError(
                f"seating_mode='{mode}' requires an 'Ortalama' / 'Average' column in {self.grades_file or self.student_file}"
            )

        if mode == "id_asc":
            records.sort(key=lambda r: r[0])
        else:
            random.shuffle(records)
            if mode == "avg_asc":
                records.sort(key=lambda r: r[2] if r[2] is not None else float("-inf"))
            elif mode == "avg_desc":
                records.sort(
                    key=lambda r: r[2] if r[2] is not None else float("-inf"),
                    reverse=True,
                )

        students = [(sid, name) for sid, name, _ in records]

        # Calculate total capacity
        total_capacity = sum(self.room_capacities.values())
        if len(students) > total_capacity:
            raise Exception(
                f"Not enough capacity in available classrooms "
                f"(need: {len(students)}, available: {total_capacity})"
            )

        # Distribute students across classrooms with seat assignments
        seating_plan = {}
        student_index = 0

        # For each classroom
        for room, capacity in self.room_capacities.items():
            room_seats = self.seat_mappings[room]
            seating_plan[room] = {}
            take_count = min(capacity, len(students) - student_index, len(room_seats))
            seat_nums = list(room_seats.keys())[:take_count]

            if mode != "random":
                seat_nums.sort(key=lambda sn: self._seat_sort_key(room_seats[sn]))

            for seat_num in seat_nums:
                seating_plan[room][seat_num] = students[student_index]
                student_index += 1

        return seating_plan, self.output_directory

    def export_to_excel(
        self,
        seating_plan: Dict[str, Dict[str, Tuple[str, str]]],
        output_directory: str,
        overwrite_output: bool = False,
        allow_prompt: bool = True,
    ):
        """Export seating plan to Excel file with specific cell mappings using templates."""
        output_dir = self._prepare_output_directory(
            output_directory,
            overwrite_output=overwrite_output,
            allow_prompt=allow_prompt,
        )

        # Clear previous list of generated files
        self.generated_excel_files = []

        # For each classroom and its students
        for room in seating_plan:
            # Load the template for this classroom
            template_path = f"Templates/Template_{room}.xlsx"
            try:
                wb = load_workbook(template_path)

                # Create two worksheets
                ws_id_only = wb.active
                ws_id_only.title = f"{room}_id_only"
                ws_full = wb.copy_worksheet(ws_id_only)
                ws_full.title = f"{room}_full"

                # Write exam name to A1 in both worksheets (preserving original logic)
                ws_id_only["A1"] = f"{self.exam_name} | {room}"
                ws_full["A1"] = f"{self.exam_name} | {room}"

                room_seats = self.seat_mappings[room]

                # Fill in students for both worksheets
                for seat_id, student_info in seating_plan[room].items():
                    if seat_id in room_seats:
                        cell = room_seats[seat_id]
                        student_id, name = student_info

                        # ID-only version
                        ws_id_only[cell] = student_id

                        # Full version with configured parameters
                        cell_parts = []
                        for param in self.cell_params:
                            if param == "seat_number":
                                cell_parts.append(f"({seat_id})")
                            elif param == "student_id":
                                cell_parts.append(student_id)
                            elif param == "name" and name:
                                cell_parts.append(name)
                        ws_full[cell] = "\n".join(cell_parts)

                # Generate single output file
                filename = f"{self.exam_name}_{room}.xlsx"
                full_output_path = output_dir / filename

                # Save the workbook with both worksheets
                wb.save(str(full_output_path))
                # Add to the list of generated files
                self.generated_excel_files.append(full_output_path)
                print(
                    f"Generated seating plan for classroom {room} with both versions: {full_output_path}"
                )

            except FileNotFoundError:
                raise Exception(
                    f"Template file not found for classroom {room}: {template_path}"
                )
            except Exception as e:
                raise Exception(f"Error processing classroom {room}: {str(e)}")

    def export_to_pdf(self, output_directory: str):
        """Convert generated Excel files to PDF format."""
        system = platform.system()

        # Clear previous list of generated PDF files
        self.generated_pdf_files = []

        if system == "Windows":
            self._export_to_pdf_windows(output_directory)
        elif system == "Linux" or system == "Darwin":
            self._export_to_pdf_linux(output_directory)
        else:
            print(f"PDF conversion is not supported on {system} system")

    def _export_to_pdf_windows(self, output_directory: str):
        """Convert Excel files to PDF on Windows using win32com."""
        try:
            print("Starting PDF conversion...")
            # Initialize Excel application once
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False  # Disable alerts for faster processing

            # Use the tracked Excel files
            total_files = len(self.generated_excel_files)

            print(f"Found {total_files} Excel files to convert")

            for idx, excel_file in enumerate(self.generated_excel_files, 1):
                print(f"Converting file {idx}/{total_files}: {excel_file.name}")

                # Convert to PDF
                pdf_path = excel_file.with_suffix(".pdf")

                # Open the workbook
                wb = excel.Workbooks.Open(str(excel_file.absolute()))

                # Export as PDF with optimized settings
                wb.ExportAsFixedFormat(
                    Type=0,  # PDF format
                    Filename=str(pdf_path.absolute()),
                    Quality=0,  # Standard quality
                    IncludeDocProperties=True,
                    IgnorePrintAreas=False,
                    OpenAfterPublish=False,
                )

                # Close workbook
                wb.Close(SaveChanges=False)

                # Add to the list of generated PDF files
                self.generated_pdf_files.append(pdf_path)
                print(f"✓ Generated PDF: {pdf_path.name}")

            # Quit Excel application
            excel.Quit()
            print("PDF conversion completed successfully!")

        except Exception as e:
            print(f"Error converting to PDF: {str(e)}")
            if "excel" in locals():
                excel.Quit()

    def _export_to_pdf_linux(self, output_directory: str):
        """Convert Excel files to PDF on Linux using LibreOffice."""
        try:
            print("Starting PDF conversion...")
            output_dir = Path(output_directory)
            # Use the tracked Excel files
            total_files = len(self.generated_excel_files)

            print(f"Found {total_files} Excel files to convert")

            for idx, excel_file in enumerate(self.generated_excel_files, 1):
                print(f"Converting file {idx}/{total_files}: {excel_file.name}")

                # Convert to PDF using LibreOffice
                pdf_path = excel_file.with_suffix(".pdf")

                # Use LibreOffice to convert
                cmd = [
                    "libreoffice",
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(output_dir),
                    str(excel_file.absolute()),
                ]

                try:
                    subprocess.run(cmd, check=True, capture_output=True, text=True)
                    # Add to the list of generated PDF files
                    self.generated_pdf_files.append(pdf_path)
                    print(f"✓ Generated PDF: {pdf_path.name}")
                except subprocess.CalledProcessError as e:
                    print(f"Error converting {excel_file.name}: {e.stderr}")
                    continue
                except FileNotFoundError:
                    print(
                        "Error: LibreOffice not found. Please install LibreOffice to convert files to PDF."
                    )
                    return

            print("PDF conversion completed successfully!")

        except Exception as e:
            print(f"Error during PDF conversion: {str(e)}")

    def merge_pdfs(self, output_directory: str):
        """Merge all generated PDF files into separate PDFs for ID-only and full versions."""
        output_dir = Path(output_directory)

        # Use the tracked PDF files
        pdf_files = sorted(self.generated_pdf_files)  # Sort for consistent order

        if not pdf_files:
            print("No PDF files found to merge.")
            return

        # Create ID-only version (first page of each PDF)
        writer_id = PdfWriter()
        for pdf_file in pdf_files:
            with open(pdf_file, "rb") as f:
                # Get the first page (ID-only version)
                reader = PdfReader(f)
                writer_id.add_page(reader.pages[0])
            print(f"Added ID-only page from {pdf_file.name}")

        merged_id_name = f"{self.exam_name}_All_Seating_Plans_Only_ID.pdf"
        merged_id_path = output_dir / merged_id_name
        with open(merged_id_path, "wb") as f_out:
            writer_id.write(f_out)
        print(f"Merged ID-only PDF created: {merged_id_path}")

        # Create full version (second page of each PDF)
        writer_full = PdfWriter()
        for pdf_file in pdf_files:
            with open(pdf_file, "rb") as f:
                # Get the second page (full version)
                reader = PdfReader(f)
                writer_full.add_page(reader.pages[1])
            print(f"Added full version page from {pdf_file.name}")

        merged_full_name = f"{self.exam_name}_All_Seating_Plans_Full.pdf"
        merged_full_path = output_dir / merged_full_name
        with open(merged_full_path, "wb") as f_out:
            writer_full.write(f_out)
        print(f"Merged full version PDF created: {merged_full_path}")

        # Create full version with tutanak
        tutanak_path = "Templates/tutanak.pdf"
        writer_tutanak = PdfWriter()
        for pdf_file in pdf_files:
            with open(pdf_file, "rb") as f:
                with open(tutanak_path, "rb") as f_tutanak:
                    # Add tutanak and the second page (full version)
                    reader_tutanak = PdfReader(f_tutanak)
                    reader_pdf = PdfReader(f)
                    writer_tutanak.add_page(reader_tutanak.pages[0])
                    writer_tutanak.add_page(reader_pdf.pages[1])
            print(f"Added tutanak and full version page from {pdf_file.name}")

        merged_with_tutanak_name = (
            f"{self.exam_name}_All_Seating_Plans_with_Tutanak_Printable.pdf"
        )
        merged_with_tutanak_path = output_dir / merged_with_tutanak_name
        with open(merged_with_tutanak_path, "wb") as f_out:
            writer_tutanak.write(f_out)
        print(
            f"Merged full version PDF with tutanak created: {merged_with_tutanak_path}"
        )

    def export_single_sheet_room_list(
        self, seating_plan: Dict[str, Dict[str, Tuple[str, str]]], output_directory: str
    ):
        """
        Export a single Excel sheet where each column is a classroom and each row is a student ID assigned to that classroom.
        """
        output_dir = Path(output_directory)
        wb = Workbook()
        ws = wb.active
        ws.title = "Room List"

        # Write the title row (merged)
        title = f"{self.exam_name}"
        ws.merge_cells(
            start_row=1, start_column=1, end_row=1, end_column=len(seating_plan) + 5
        )
        ws.cell(row=1, column=1, value=title)
        ws.cell(row=1, column=1).font = Font(bold=True, size=12)
        ws.cell(row=1, column=1).alignment = Alignment(
            horizontal="center", vertical="center"
        )
        ws.row_dimensions[1].height = 20  # Make the title row taller

        # Write classroom headers
        for col, room in enumerate(seating_plan.keys(), 1):
            ws.cell(row=2, column=col, value=room)
            ws.cell(row=2, column=col).font = Font(bold=True)
            ws.cell(row=2, column=col).alignment = Alignment(horizontal="center")

        # Find the max number of students in any room
        max_students = max(len(students) for students in seating_plan.values())

        # Write student IDs under each classroom
        for col, room in enumerate(seating_plan.keys(), 1):
            students = list(seating_plan[room].values())
            for row in range(max_students):
                if row < len(students):
                    student_id = students[row][0]
                    cell = ws.cell(row=row + 3, column=col, value=student_id)
                    cell.alignment = Alignment(horizontal="center")
                    cell.font = Font(size=5.5)  # Smaller font size
                    ws.row_dimensions[row + 3].height = 7.5  # Smaller row height

        # Adjust column widths
        for col in range(1, len(seating_plan) + 1):
            ws.column_dimensions[chr(64 + col)].width = 16

        # Set print settings to fit all columns on one page (width-wise)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE

        # Reduce print margins (in inches)
        ws.page_margins.left = 0.2
        ws.page_margins.right = 0.2
        ws.page_margins.top = 0.2
        ws.page_margins.bottom = 0.2
        ws.page_margins.header = 0.1
        ws.page_margins.footer = 0.1

        # Save the file
        room_list_file = output_dir / f"{self.exam_name}_SingleSheetRoomList.xlsx"
        wb.save(str(room_list_file))
        print(f"Generated single-sheet room list Excel file: {room_list_file}")

        # Export to PDF
        system = platform.system()
        if system == "Windows":
            try:
                excel = win32com.client.Dispatch("Excel.Application")
                excel.Visible = False
                excel.DisplayAlerts = False

                wb = excel.Workbooks.Open(str(room_list_file.absolute()))
                pdf_path = room_list_file.with_suffix(".pdf")

                wb.ExportAsFixedFormat(
                    Type=0,  # PDF format
                    Filename=str(pdf_path.absolute()),
                    Quality=0,  # Standard quality
                    IncludeDocProperties=True,
                    IgnorePrintAreas=False,
                    OpenAfterPublish=False,
                )

                wb.Close(SaveChanges=False)
                excel.Quit()
                print(f"Generated room list PDF: {pdf_path}")

            except Exception as e:
                print(f"Error converting room list to PDF: {str(e)}")
                if "excel" in locals():
                    excel.Quit()

        elif system == "Linux" or system == "Darwin":
            try:
                pdf_path = room_list_file.with_suffix(".pdf")
                cmd = [
                    "libreoffice",
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(output_dir),
                    str(room_list_file.absolute()),
                ]

                subprocess.run(cmd, check=True, capture_output=True, text=True)
                print(f"Generated room list PDF: {pdf_path}")

            except subprocess.CalledProcessError as e:
                print(f"Error converting room list to PDF: {e.stderr}")
            except FileNotFoundError:
                print(
                    "Error: LibreOffice not found. Please install LibreOffice to convert files to PDF."
                )
        else:
            print(f"PDF conversion is not supported on {system} system")


def parse_arguments():
    """Parse command line arguments."""
    parser = argparse.ArgumentParser(description="Generate exam seating plan.")
    parser.add_argument(
        "-c",
        "--config",
        type=str,
        default="configuration.json",
        help="Path to configuration file (default: configuration.json)",
    )
    parser.add_argument(
        "-i",
        "--input",
        type=str,
        default="input.json",
        help="Path to input file (default: input.json)",
    )
    parser.add_argument(
        "--pdf-only",
        action="store_true",
        help="Only perform PDF operations (convert Excel to PDF and merge) without generating new seating plans",
    )
    parser.add_argument(
        "--mode",
        choices=["random", "avg_asc", "avg_desc", "id_asc"],
        help="Seating order mode (overrides seating_mode in input.json)",
    )
    parser.add_argument(
        "--seed", type=int, help="Random seed for reproducible student shuffling"
    )
    parser.add_argument(
        "--overwrite-output",
        action="store_true",
        help="Overwrite output directory if it already exists",
    )
    return parser.parse_args()


def run_generation_pipeline(
    config_file: str = "configuration.json",
    input_file: str = "input.json",
    pdf_only: bool = False,
    seed: int = None,
    seating_mode: str = None,
    overwrite_output: bool = False,
    allow_prompt: bool = True,
) -> Dict[str, object]:
    """Run the full seating plan pipeline and return generated artifact paths."""
    if seed is not None:
        random.seed(seed)
        print(f"Using random seed: {seed}")

    generator = SeatingPlanGenerator(config_file, input_file)
    if seating_mode is not None:
        generator.seating_mode = seating_mode

    if not pdf_only:
        seating_plan, output_directory = generator.generate_seating_plan()
        generator.export_to_excel(
            seating_plan,
            output_directory,
            overwrite_output=overwrite_output,
            allow_prompt=allow_prompt,
        )
        print(
            f"Seating plan has been generated successfully! Output saved to: {output_directory}"
        )
        generator.export_single_sheet_room_list(seating_plan, output_directory)
    else:
        output_directory = generator.output_directory
        excel_dir = Path(output_directory)
        generator.generated_excel_files = list(
            excel_dir.glob(f"{generator.exam_name}_*.xlsx")
        )

        if not generator.generated_excel_files:
            raise Exception(
                f"No Excel files found for exam '{generator.exam_name}' in {output_directory}"
            )

        print(f"Found {len(generator.generated_excel_files)} Excel files to process")

    generator.export_to_pdf(output_directory)
    print("PDF files have been generated successfully!")

    generator.merge_pdfs(output_directory)
    print("Merged PDFs have been created successfully!")

    return {
        "output_directory": output_directory,
        "excel_files": [str(path) for path in generator.generated_excel_files],
        "pdf_files": [str(path) for path in generator.generated_pdf_files],
        "exam_name": generator.exam_name,
    }


def main():
    try:
        # Parse command line arguments
        args = parse_arguments()
        run_generation_pipeline(
            config_file=args.config,
            input_file=args.input,
            pdf_only=args.pdf_only,
            seed=args.seed,
            seating_mode=args.mode,
            overwrite_output=args.overwrite_output,
            allow_prompt=True,
        )

    except Exception as e:
        print(f"Error: {str(e)}")


if __name__ == "__main__":
    main()
