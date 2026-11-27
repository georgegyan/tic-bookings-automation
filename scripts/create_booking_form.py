
import os
import win32com.client


# ==================================================
# TIC BOOKINGS - FORM GENERATOR
# Stage 1: Create frmBooking and its header
# ==================================================

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DATABASE_PATH = os.path.join(
    BASE_DIR, "data", "output", "TIC_Bookings.accdb"
)

LOGO_PATH = os.path.join(
    BASE_DIR, "data", "input", "TIC_Logo.png"
)

FORM_NAME = "frmBooking"

# Microsoft Access constants
AC_FORM = 2
AC_LABEL = 100
AC_IMAGE = 103
AC_HEADER = 1
AC_DETAIL = 0
AC_DESIGN_VIEW = 1
AC_SAVE_YES = 1

# Colours
TEAL = 7895583       # #1F7A78
WHITE = 16777215
GREY = 7368816

# Access command: Form Header/Footer
AC_CMD_FORM_HDR_FTR = 36


def validate_files():
    """Confirm that the required files exist."""

    if not os.path.isfile(DATABASE_PATH):
        raise FileNotFoundError(
            f"Database not found: {DATABASE_PATH}"
        )

    if not os.path.isfile(LOGO_PATH):
        raise FileNotFoundError(
            f"TIC logo not found: {LOGO_PATH}"
        )


def form_already_exists(access):
    """Check whether frmBooking already exists."""

    forms = access.CurrentProject.AllForms

    for index in range(forms.Count):
        if forms.Item(index).Name == FORM_NAME:
            return True

    return False


def create_booking_form():
    access = None
    database_open = False

    try:
        validate_files()

        print("=" * 55)
        print("TIC BOOKINGS - FORM GENERATOR")
        print("=" * 55)

        print("\nStarting Microsoft Access...")

        access = win32com.client.DispatchEx(
            "Access.Application"
        )

        access.Visible = True

        print("Opening TIC_Bookings.accdb...")

        access.OpenCurrentDatabase(DATABASE_PATH)
        database_open = True

        if form_already_exists(access):
            raise FileExistsError(
                f"{FORM_NAME} already exists. "
                "No existing form has been overwritten."
            )

        # ------------------------------------------
        # 1. Create the initial form
        # ------------------------------------------

        print("\nCreating the booking form...")

        form = access.CreateForm()
        temporary_name = form.Name

        print(f"Temporary form created: {temporary_name}")

        # Save the initial form before manipulating it.
        access.DoCmd.Save(AC_FORM, temporary_name)

        access.DoCmd.Close(
            AC_FORM,
            temporary_name,
            AC_SAVE_YES
        )

        # Rename the saved form.
        access.DoCmd.Rename(
            FORM_NAME,
            AC_FORM,
            temporary_name
        )

        print(f"Form renamed to {FORM_NAME}.")

        # ------------------------------------------
        # 2. Reopen in Design View
        # ------------------------------------------

        print("Opening form in Design View...")

        access.DoCmd.OpenForm(
            FORM_NAME,
            AC_DESIGN_VIEW
        )

        # Retrieve the registered form from Access.
        form = access.Forms.Item(FORM_NAME)

        # ------------------------------------------
        # 3. Configure the form
        # ------------------------------------------

        print("Configuring form properties...")

        form.RecordSource = "tblBooking"
        form.Caption = "Ticket Booking"
        form.DefaultView = 0
        form.NavigationButtons = False
        form.DividingLines = False
        form.Width = 10000

        # ------------------------------------------
        # 4. Enable the form header
        # ------------------------------------------

        print("Creating the form header...")

        access.DoCmd.RunCommand(AC_CMD_FORM_HDR_FTR)

        # Retrieve the form again after the design change.
        # Retrieve the registered form after the design change.
        form = access.Forms.Item(FORM_NAME)

        print("Form header enabled successfully.") 

        # ------------------------------------------
        # 5. Add the TIC logo
        # ------------------------------------------

        print("Adding TIC logo...")

        logo = access.CreateControl(
            FORM_NAME,
            AC_IMAGE,
            AC_HEADER,
            "",
            "",
            400,
            200,
            1500,
            1200
        )

        logo.Picture = LOGO_PATH
        logo.SizeMode = 3

        # ------------------------------------------
        # 6. Add the title
        # ------------------------------------------

        print("Adding Ticket Booking title...")

        title = access.CreateControl(
            FORM_NAME,
            AC_LABEL,
            AC_HEADER,
            "",
            "",
            2200,
            300,
            5000,
            550
        )

        title.Caption = "Ticket Booking"
        title.FontName = "Arial"
        title.FontSize = 22
        title.FontBold = True
        title.ForeColor = TEAL
        title.BackStyle = 0

        # ------------------------------------------
        # 7. Add the subtitle
        # ------------------------------------------

        print("Adding form subtitle...")

        subtitle = access.CreateControl(
            FORM_NAME,
            AC_LABEL,
            AC_HEADER,
            "",
            "",
            2250,
            900,
            5500,
            300
        )

        subtitle.Caption = "Takoradi Intercity Coaches"
        subtitle.FontName = "Arial"
        subtitle.FontSize = 10
        subtitle.ForeColor = GREY
        subtitle.BackStyle = 0

        # ------------------------------------------
        # 8. Save the completed form
        # ------------------------------------------

        print("Saving form...")

        access.DoCmd.Save(AC_FORM, FORM_NAME)

        print("\n" + "=" * 55)
        print("STAGE 1 COMPLETED")
        print("=" * 55)

        print(f"Form: {FORM_NAME}")
        print("Record source: tblBooking")
        print("Header: Created")
        print("TIC logo: Added")
        print("Title: Ticket Booking")
        print("Subtitle: Added")
        print("\nThe form is open in Microsoft Access Design View.")

        input("\nPress Enter to close Microsoft Access...")

    except Exception as error:
        print("\nFORM GENERATION FAILED")
        print(f"Error: {error}")
        raise

    finally:
        if access is not None:
            try:
                if database_open:
                    access.CloseCurrentDatabase()

                access.Quit()

            except Exception:
                pass


if __name__ == "__main__":
    create_booking_form()
