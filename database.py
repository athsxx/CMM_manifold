import sqlite3
import os
import openpyxl

def init_db(db_path="cmm_database.db"):
    """Initialize the SQLite database and create tables if they do not exist."""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS cmm_measurements (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            part_name TEXT,
            revision TEXT,
            serial_number TEXT,
            sr_no TEXT,
            axis TEXT,
            nominal REAL,
            meas REAL,
            deviation REAL,
            feature TEXT,
            description TEXT,
            source_file TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()
    conn.close()

def clear_db(db_path="cmm_database.db"):
    """Clear all records from the measurements table."""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("DELETE FROM cmm_measurements")
    conn.commit()
    conn.close()

def insert_measurements(measurements, db_path="cmm_database.db"):
    """Insert a list of measurement dictionaries into the database."""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.executemany("""
        INSERT INTO cmm_measurements 
        (part_name, revision, serial_number, sr_no, axis, nominal, meas, deviation, feature, description, source_file)
        VALUES 
        (:part_name, :revision, :serial_number, :sr_no, :axis, :nominal, :meas, :deviation, :feature, :description, :source_file)
    """, measurements)
    conn.commit()
    conn.close()

def get_measurements_by_serial(serial_number, db_path="cmm_database.db"):
    """Retrieve all measurements for a specific serial number."""
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    cursor.execute("""
        SELECT * FROM cmm_measurements 
        WHERE serial_number = ?
    """, (serial_number,))
    rows = cursor.fetchall()
    conn.close()
    return [dict(row) for row in rows]

def get_all_serials(db_path="cmm_database.db"):
    """Get a list of all unique serial numbers stored in the database."""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("SELECT DISTINCT serial_number FROM cmm_measurements")
    serials = [row[0] for row in cursor.fetchall() if row[0]]
    conn.close()
    return serials

def export_to_excel(excel_path, db_path="cmm_database.db"):
    """Export the compiled measurements database to a single Excel file."""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("""
        SELECT part_name, revision, serial_number, sr_no, axis, nominal, meas, deviation, feature, description, source_file, created_at
        FROM cmm_measurements
        ORDER BY serial_number, part_name, revision, id
    """)
    rows = cursor.fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Compiled CMM Database"

    # Set up headers
    headers = [
        "Part Name", "Revision", "Serial Number", "SR NO", "Axis", 
        "Nominal", "Measured", "Deviation", "Feature", "Description", 
        "Source File", "Imported At"
    ]
    ws.append(headers)

    # Style headers
    header_font = openpyxl.styles.Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = openpyxl.styles.PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    # Append rows
    for row in rows:
        ws.append(row)

    # Auto-adjust column widths
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

    wb.save(excel_path)
