
from pathlib import Path
from datetime import datetime, date, time
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel
import win32com.client
import traceback


# --------------------------------------------------
# 1. PROJECT PATHS AND SETTINGS
# --------------------------------------------------

PROJECT_ROOT = Path(__file__).resolve().parent.parent

INPUT_FILE = PROJECT_ROOT / "data" / "input" / "Takoradi_Bus_Bookings.xlsx"
OUTPUT_DIR = PROJECT_ROOT / "data" / "output"
DATABASE_FILE = OUTPUT_DIR / "TIC_Bookings.accdb"

SHEET_NAME = "Bookings"

# Access constants
ACCESS_FORMAT_2007 = 12
DB_FAIL_ON_ERROR = 128
DB_OPEN_DYNASET = 2


# --------------------------------------------------
# 2. EXPECTED TABLE FIELDS
# --------------------------------------------------

FIELDS = [
    "FirstName",
    "LastName",
    "Phone",
    "Destination",
    "TravelDate",
    "DepartureTime",
    "SeatNumber",
    "TravelClass",
    "Fare",
    "Paid",
]

# Match common Excel header variations.
ALIASES = {
    "firstname": "FirstName",
    "lastname": "LastName",
    "phone": "Phone",
    "phonenumber": "Phone",
    "destination": "Destination",
    "traveldate": "TravelDate",
    "departuretime": "DepartureTime",
    "seatnumber": "SeatNumber",
    "travelclass": "TravelClass",
    "fare": "Fare",
    "paid": "Paid",
}


# --------------------------------------------------
# 3. HELPER FUNCTIONS
# --------------------------------------------------

def normalize_header(value):
    """Normalize Excel column headings for matching."""
    return "".join(
        character.lower()
        for character in str(value)
        if character.isalnum()
    )


def convert_date(value):
    """Convert Excel date values into Python datetime values."""

    if value is None or value == "":
        return None

    if isinstance(value, datetime):
        return value

    if isinstance(value, date):
        return datetime.combine(value, time.min)

    if isinstance(value, (int, float)):
        converted = from_excel(value)
        if isinstance(converted, datetime):
            return converted
        if isinstance(converted, date):
            return datetime.combine(converted, time.min)

    if isinstance(value, str):
        for date_format in (
            "%Y-%m-%d",
            "%d/%m/%Y",
            "%m/%d/%Y",
        ):
            try:
                return datetime.strptime(value.strip(), date_format)
            except ValueError:
                continue

    raise ValueError(f"Cannot convert date value: {value!r}")


def convert_time(value):
    """Convert Excel time values into datetime values for Access."""

    if value is None or value == "":
        return None

    if isinstance(value, datetime):
        return value

    if isinstance(value, time):
        return datetime.combine(date(1899, 12, 30), value)

    if isinstance(value, (int, float)):
        converted = from_excel(value)

        if isinstance(converted, datetime):
            return converted

        if isinstance(converted, time):
            return datetime.combine(date(1899, 12, 30), converted)

    if isinstance(value, str):
        for time_format in ("%H:%M:%S", "%H:%M", "%I:%M %p"):
            try:
                parsed = datetime.strptime(value.strip(), time_format)
                return parsed
            except ValueError:
                continue

    raise ValueError(f"Cannot convert time value: {value!r}")


def convert_paid(value):
    """Convert common Excel Yes/No values into Boolean values."""

    if isinstance(value, bool):
        return value

    if value is None or value == "":
        return False

    if isinstance(value, (int, float)):
        return bool(value)

    normalized = str(value).strip().lower()

    if normalized in ("yes", "y", "true", "1", "paid"):
        return True

    if normalized in ("no", "n", "false", "0", "unpaid"):
        return False

    raise ValueError(f"Unrecognized Paid value: {value!r}")


def prepare_value(field, value, workbook):
    """Convert an Excel value to the appropriate Access field value."""

    if value is None or value == "":
        return None

    if field in ("FirstName", "LastName", "Phone", "Destination"):
        return str(value).strip()

    if field == "TravelDate":
        return convert_date(value)

    if field == "DepartureTime":
        if isinstance(value, (int, float)):
            converted = from_excel(value, workbook.epoch)
            if isinstance(converted, datetime):
                return converted
            if isinstance(converted, time):
                return datetime.combine(date(1899, 12, 30), converted)

        return convert_time(value)

    if field in ("SeatNumber", "TravelClass"):
        number = int(value)

        if field == "TravelClass" and number not in (1, 2):
            raise ValueError(
                f"TravelClass must be 1 or 2, received {value!r}"
            )

        return number

    if field == "Fare":
        return float(value)

    if field == "Paid":
        return convert_paid(value)

    return value


# --------------------------------------------------
# 4. READ THE EXCEL WORKBOOK
# --------------------------------------------------

def read_bookings():
    print("\nReading Excel workbook...")

    if not INPUT_FILE.exists():
        raise FileNotFoundError(
            f"Excel workbook not found: {INPUT_FILE}"
        )

    workbook = load_workbook(
        INPUT_FILE,
        data_only=True,
    )

    if SHEET_NAME not in workbook.sheetnames:
        raise ValueError(
            f"Worksheet '{SHEET_NAME}' not found. "
            f"Available sheets: {workbook.sheetnames}"
        )

    worksheet = workbook[SHEET_NAME]

    headers = [
        cell.value
        for cell in worksheet[1]
    ]

    column_map = {}

    for column_number, header in enumerate(headers):
        if header is None:
            continue

        normalized = normalize_header(header)
        canonical = ALIASES.get(normalized)

        if canonical:
            column_map[canonical] = column_number

    missing_fields = [
        field
        for field in FIELDS
        if field not in column_map
    ]

    if missing_fields:
        raise ValueError(
            "The Excel workbook is missing required columns: "
            + ", ".join(missing_fields)
            + f"\nActual headings: {headers}"
        )

    bookings = []

    for row_number, row in enumerate(
        worksheet.iter_rows(min_row=2, values_only=True),
        start=2,
    ):
        if all(value is None for value in row):
            continue

        record = {}

        for field in FIELDS:
            column_number = column_map[field]
            raw_value = row[column_number]

            try:
                record[field] = prepare_value(
                    field,
                    raw_value,
                    workbook,
                )
            except Exception as error:
                raise ValueError(
                    f"Problem in Excel row {row_number}, "
                    f"field '{field}': {error}"
                ) from error

        # Combine the departure time with the actual travel date.
        # This avoids passing Excel's 1899 reference date to Access.

        if (
            record["DepartureTime"] is not None
            and record["TravelDate"] is not None
        ):
            record["DepartureTime"] = datetime.combine(
                record["TravelDate"].date(),
                record["DepartureTime"].time(),
            )

        bookings.append(record)


    workbook.close()

    print(f"Excel records found: {len(bookings)}")

    return bookings


# --------------------------------------------------
# 5. CREATE THE ACCESS TABLE
# --------------------------------------------------

def create_table(database):
    print("\nCreating tblBooking...")

    sql = """
    CREATE TABLE tblBooking (
        BookingID COUNTER
            CONSTRAINT PrimaryKey PRIMARY KEY,
        FirstName TEXT(100),
        LastName TEXT(100),
        Phone TEXT(30),
        Destination TEXT(100),
        TravelDate DATETIME,
        DepartureTime DATETIME,
        SeatNumber LONG,
        TravelClass LONG,
        Fare CURRENCY,
        Paid YESNO
    )
    """

    database.Execute(sql, DB_FAIL_ON_ERROR)

    print("tblBooking created successfully.")


# --------------------------------------------------
# 6. INSERT EXCEL RECORDS
# --------------------------------------------------


def import_bookings(database, bookings):
    print("\nImporting booking records...")

    recordset = database.OpenRecordset(
        "tblBooking",
        DB_OPEN_DYNASET,
    )

    try:
        for index, booking in enumerate(bookings, start=1):
            print(f"\nProcessing booking {index}/{len(bookings)}")

            recordset.AddNew()

            for field in FIELDS:
                value = booking[field]

                try:
                    recordset.Fields.Item(field).Value = value

                    print(
                        f"  OK: {field} = {value!r} "
                        f"(type: {type(value).__name__})"
                    )

                except Exception as error:
                    print("\nFIELD ASSIGNMENT FAILED!")
                    print(f"Record number: {index}")
                    print(f"Field: {field}")
                    print(f"Value: {value!r}")
                    print(f"Python type: {type(value).__name__}")
                    print(f"Error: {error}")

                    recordset.CancelUpdate()
                    raise

            recordset.Update()

    finally:
        recordset.Close()

    print("\nExcel import completed.")



# --------------------------------------------------
# 7. VERIFY DATABASE
# --------------------------------------------------

def verify_database(database):
    print("\nVerifying generated database...")

    recordset = database.OpenRecordset(
        "SELECT COUNT(*) AS TotalRecords FROM tblBooking",
    )

    try:
        total = recordset.Fields.Item("TotalRecords").Value
    finally:
        recordset.Close()

    print(f"Total records in tblBooking: {total}")

    if total != 15:
        raise RuntimeError(
            f"Expected 15 records, but found {total}."
        )

    print("Record count verification passed.")


# --------------------------------------------------
# 8. MAIN PROGRAM
# --------------------------------------------------

def main():
    access = None
    database = None
    database_created = False

    try:
        print("=" * 55)
        print("TIC BOOKINGS - ACCESS DATABASE GENERATOR")
        print("=" * 55)

        OUTPUT_DIR.mkdir(
            parents=True,
            exist_ok=True,
        )

        if DATABASE_FILE.exists():
            raise FileExistsError(
                f"\nDatabase already exists:\n{DATABASE_FILE}\n"
                "Move or rename the existing file before running "
                "this script again. It will not overwrite your work."
            )

        bookings = read_bookings()

        if len(bookings) != 15:
            raise ValueError(
                f"Expected 15 original records, "
                f"but Excel contains {len(bookings)}."
            )

        print("\nStarting Microsoft Access...")

        access = win32com.client.DispatchEx(
            "Access.Application"
        )

        access.Visible = True

        print(f"Microsoft Access version: {access.Version}")

        print("\nCreating genuine Access database...")

        access.NewCurrentDatabase(
            str(DATABASE_FILE),
            ACCESS_FORMAT_2007,
        )

        database_created = True

        database = access.CurrentDb()

        create_table(database)

        import_bookings(
            database,
            bookings,
        )

        verify_database(database)

        print("\n" + "=" * 55)
        print("DATABASE CREATED SUCCESSFULLY!")
        print("=" * 55)
        print(f"\nDatabase location:\n{DATABASE_FILE}")
        print("\nYou can now inspect the database in Microsoft Access.")

        input("\nPress Enter to close the database and Access...")

    except Exception as error:
        print("\nDATABASE GENERATION FAILED!")
        print(f"Reason: {error}")
        traceback.print_exc()

        if database_created:
            print(
                "\nA partial database may have been created. "
                "Inspect it before attempting another run."
            )

    finally:
        database = None

        if access is not None:
            try:
                access.CloseCurrentDatabase()
            except Exception:
                pass

            try:
                access.Quit()
            except Exception:
                pass


if __name__ == "__main__":
    main()
