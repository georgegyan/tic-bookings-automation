
import os
import win32com.client


# ==================================================
# TIC BOOKINGS - FIELD GENERATOR
# Stage 3: Add fields to the two booking tabs
# ==================================================

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DATABASE_PATH = os.path.join(
    BASE_DIR, "data", "output", "TIC_Bookings.accdb"
)

FORM_NAME = "frmBooking"
TAB_NAME = "tabBooking"

# Microsoft Access constants
AC_FORM = 2
AC_LABEL = 100
AC_TEXTBOX = 109
AC_DETAIL = 0
AC_DESIGN_VIEW = 1
AC_SAVE_YES = 1

TEAL = 7895583

# Fields and their display labels.
PASSENGER_FIELDS = [
    ("FirstName", "First Name"),
    ("LastName", "Last Name"),
    ("Phone", "Phone Number"),
]

TRIP_FIELDS = [
    ("Destination", "Destination"),
    ("TravelDate", "Travel Date"),
    ("DepartureTime", "Departure Time"),
    ("SeatNumber", "Seat Number"),
    ("TravelClass", "Travel Class"),
    ("Fare", "Fare (GH¢)"),
    ("Paid", "Paid"),
]


def validate_database():
    if not os.path.isfile(DATABASE_PATH):
        raise FileNotFoundError(
            f"Database not found: {DATABASE_PATH}"
        )


def control_exists(form, control_name):
    for index in range(form.Controls.Count):
        if form.Controls.Item(index).Name == control_name:
            return True

    return False


def add_field(access, form, page, field_name, caption, top):
    """Create a label and a bound text box on a tab page."""

    label_name = f"lbl{field_name}"
    textbox_name = f"txt{field_name}"

    if control_exists(form, label_name) or control_exists(form, textbox_name):
        raise RuntimeError(
            f"Controls for {field_name} already exist. "
            "No duplicate controls were created."
        )

    # Create the field label.
    label = access.CreateControl(
        FORM_NAME,
        AC_LABEL,
        AC_DETAIL,
        page.Name,
        "",
        600,
        top,
        1900,
        350
    )

    label.Name = label_name
    label.Caption = caption
    label.FontName = "Arial"
    label.FontSize = 10
    label.FontBold = True
    label.ForeColor = TEAL
    label.BackStyle = 0

    # Create the bound text box.
    textbox = access.CreateControl(
        FORM_NAME,
        AC_TEXTBOX,
        AC_DETAIL,
        page.Name,
        field_name,
        2700,
        top,
        3800,
        350
    )

    textbox.Name = textbox_name
    textbox.FontName = "Arial"
    textbox.FontSize = 11
    textbox.Height = 350

    print(f"Added {caption} -> {field_name}")


def add_booking_fields():
    access = None
    database_open = False
    form_open = False

    try:
        validate_database()

        print("=" * 55)
        print("TIC BOOKINGS - FIELD GENERATOR")
        print("=" * 55)

        print("\nStarting Microsoft Access...")

        access = win32com.client.DispatchEx(
            "Access.Application"
        )

        access.Visible = True

        print("Opening database...")

        access.OpenCurrentDatabase(DATABASE_PATH)
        database_open = True

        print("Opening frmBooking in Design View...")

        access.DoCmd.OpenForm(
            FORM_NAME,
            AC_DESIGN_VIEW
        )

        form_open = True
        form = access.Forms.Item(FORM_NAME)

        # Find the tab control.
        if not control_exists(form, TAB_NAME):
            raise RuntimeError(
                f"Tab control '{TAB_NAME}' was not found."
            )

        tab = form.Controls.Item(TAB_NAME)
        pages = tab.Pages

        if pages.Count < 2:
            raise RuntimeError(
                "The booking form does not have two tab pages."
            )

        passenger_page = pages.Item(0)
        trip_page = pages.Item(1)

        print("\nAdding Passenger fields...")

        for index, (field_name, caption) in enumerate(
            PASSENGER_FIELDS
        ):
            add_field(
                access,
                form,
                passenger_page,
                field_name,
                caption,
                600 + (index * 800)
            )

        print("\nAdding Trip and payment fields...")

        for index, (field_name, caption) in enumerate(
            TRIP_FIELDS
        ):
            add_field(
                access,
                form,
                trip_page,
                field_name,
                caption,
                450 + (index * 600)
            )

        print("\nSaving frmBooking...")

        access.DoCmd.Save(
            AC_FORM,
            FORM_NAME
        )

        print("\n" + "=" * 55)
        print("STAGE 3 COMPLETED")
        print("=" * 55)

        print("Passenger fields: 3")
        print("Trip and payment fields: 7")
        print("BookingID: Excluded")
        print("All controls are bound to tblBooking.")

        print("\nThe form is open in Design View.")

        input("\nPress Enter to close Microsoft Access...")

    except Exception as error:
        print("\nFIELD GENERATION FAILED")
        print(f"Error: {error}")
        raise

    finally:
        if access is not None:
            try:
                if form_open:
                    access.DoCmd.Close(
                        AC_FORM,
                        FORM_NAME,
                        AC_SAVE_YES
                    )

                if database_open:
                    access.CloseCurrentDatabase()

                access.Quit()

            except Exception:
                pass


if __name__ == "__main__":
    add_booking_fields()
