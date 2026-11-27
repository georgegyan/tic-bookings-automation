
import os
import win32com.client


# ==================================================
# TIC BOOKINGS - TAB CONTROL GENERATOR
# Stage 2: Passenger and Trip and payment tabs
# ==================================================

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DATABASE_PATH = os.path.join(
    BASE_DIR, "data", "output", "TIC_Bookings.accdb"
)

FORM_NAME = "frmBooking"
TAB_NAME = "tabBooking"

# Microsoft Access constants
AC_FORM = 2
AC_TAB_CONTROL = 123
AC_DETAIL = 0
AC_DESIGN_VIEW = 1
AC_SAVE_YES = 1


def validate_database():
    if not os.path.isfile(DATABASE_PATH):
        raise FileNotFoundError(
            f"Database not found: {DATABASE_PATH}"
        )


def control_exists(form, control_name):
    """Check whether a control already exists on the form."""

    for index in range(form.Controls.Count):
        if form.Controls.Item(index).Name == control_name:
            return True

    return False


def add_booking_tabs():
    access = None
    database_open = False
    form_open = False

    try:
        validate_database()

        print("=" * 55)
        print("TIC BOOKINGS - TAB CONTROL GENERATOR")
        print("=" * 55)

        print("\nStarting Microsoft Access...")

        access = win32com.client.DispatchEx(
            "Access.Application"
        )

        access.Visible = True

        print("Opening TIC_Bookings.accdb...")

        access.OpenCurrentDatabase(DATABASE_PATH)
        database_open = True

        # Confirm that frmBooking exists.
        forms = access.CurrentProject.AllForms

        form_found = False

        for index in range(forms.Count):
            if forms.Item(index).Name == FORM_NAME:
                form_found = True
                break

        if not form_found:
            raise FileNotFoundError(
                f"{FORM_NAME} does not exist in the database."
            )

        print("Opening frmBooking in Design View...")

        access.DoCmd.OpenForm(
            FORM_NAME,
            AC_DESIGN_VIEW
        )

        form_open = True

        form = access.Forms.Item(FORM_NAME)

        # Prevent accidental duplicate tab controls.
        if control_exists(form, TAB_NAME):
            raise RuntimeError(
                f"{TAB_NAME} already exists. "
                "No duplicate tab control was created."
            )

        print("\nCreating tab control...")

        tab = access.CreateControl(
            FORM_NAME,
            AC_TAB_CONTROL,
            AC_DETAIL,
            "",
            "",
            400,
            300,
            9200,
            5000
        )

        tab.Name = TAB_NAME

        print("Tab control created.")

        # Access normally creates two default pages
        # when a new tab control is inserted.
        pages = tab.Pages

        print(f"Default pages found: {pages.Count}")

        if pages.Count < 2:
            raise RuntimeError(
                "Access created fewer than two tab pages. "
                "The form has been left open for inspection."
            )

        # Configure the first page.
        passenger_page = pages.Item(0)
        passenger_page.Caption = "Passenger"

        # Configure the second page.
        trip_page = pages.Item(1)
        trip_page.Caption = "Trip and payment"

        print("Passenger tab configured.")
        print("Trip and payment tab configured.")

        # Save the form.
        print("\nSaving frmBooking...")

        access.DoCmd.Save(
            AC_FORM,
            FORM_NAME
        )

        print("\n" + "=" * 55)
        print("STAGE 2 COMPLETED")
        print("=" * 55)

        print(f"Form: {FORM_NAME}")
        print(f"Tab control: {TAB_NAME}")
        print("Page 1: Passenger")
        print("Page 2: Trip and payment")

        print("\nThe form is open in Design View.")

        input("\nPress Enter to close Microsoft Access...")

    except Exception as error:
        print("\nTAB GENERATION FAILED")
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
    add_booking_tabs()
