
import os
import win32com.client


# ==================================================
# TIC BOOKINGS - SPECIALISED CONTROLS
# Stage 4: Destination, TravelClass and Paid
# ==================================================

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DATABASE_PATH = os.path.join(
    BASE_DIR, "data", "output", "TIC_Bookings.accdb"
)

FORM_NAME = "frmBooking"
TAB_NAME = "tabBooking"

# Access constants
AC_FORM = 2
AC_COMBOBOX = 111
AC_OPTION_GROUP = 107
AC_OPTION_BUTTON = 105
AC_CHECKBOX = 106
AC_LABEL = 100
AC_DETAIL = 0
AC_DESIGN_VIEW = 1
AC_SAVE_YES = 1


def get_control(form, name):
    """Get an existing form control by name."""

    try:
        return form.Controls.Item(name)
    except Exception:
        return None


def get_last_control(form):
    """Retrieve the most recently created control."""

    return form.Controls.Item(form.Controls.Count - 1)


def create_control(
    access, form, control_type, parent,
    name, left, top, width, height
):
    """Create a control and rename it through the form collection."""

    access.CreateControl(
        FORM_NAME,
        control_type,
        AC_DETAIL,
        parent,
        "",
        left,
        top,
        width,
        height
    )

    control = get_last_control(form)
    control.Name = name

    return form.Controls.Item(name)


def create_specialised_controls():

    access = None
    database_open = False
    form_open = False

    try:
        if not os.path.isfile(DATABASE_PATH):
            raise FileNotFoundError(DATABASE_PATH)

        print("=" * 55)
        print("TIC BOOKINGS - SPECIALISED CONTROLS")
        print("=" * 55)

        access = win32com.client.DispatchEx(
            "Access.Application"
        )

        access.Visible = True

        print("\nOpening database...")
        access.OpenCurrentDatabase(DATABASE_PATH)
        database_open = True

        print("Opening frmBooking in Design View...")
        access.DoCmd.OpenForm(FORM_NAME, AC_DESIGN_VIEW)
        form_open = True

        form = access.Forms.Item(FORM_NAME)

        tab = form.Controls.Item(TAB_NAME)
        trip_page = tab.Pages.Item(1)

        # ------------------------------------------
        # 1. DESTINATION COMBO BOX
        # ------------------------------------------

        print("\nChecking Destination combo box...")

        combo = get_control(form, "cboDestination")

        if combo is None:
            combo = create_control(
                access, form, AC_COMBOBOX, trip_page.Name,
                "cboDestination", 2700, 450, 3800, 400
            )

        combo = form.Controls.Item("cboDestination")
        combo.ControlSource = "Destination"
        combo.RowSourceType = "Value List"
        combo.RowSource = "Accra;Kumasi;Cape Coast;Tarkwa"
        combo.BoundColumn = 1
        combo.ColumnCount = 1
        combo.LimitToList = True
        combo.ListRows = 4

        print("Destination combo box ready.")

        # ------------------------------------------
        # 2. TRAVEL CLASS OPTION GROUP
        # ------------------------------------------

        print("\nChecking TravelClass option group...")

        option_group = get_control(form, "optTravelClass")

        if option_group is None:
            option_group = create_control(
                access, form, AC_OPTION_GROUP, trip_page.Name,
                "optTravelClass", 2700, 2850, 3800, 700
            )

        option_group = form.Controls.Item("optTravelClass")
        option_group.ControlSource = "TravelClass"

        # ------------------------------------------
        # STANDARD OPTION BUTTON
        # ------------------------------------------

        print("\nPreparing Standard option...")

        standard = get_control(form, "optStandard")

        if standard is None:
            standard = create_control(
                access, form, AC_OPTION_BUTTON, "optTravelClass",
                "optStandard", 150, 150, 250, 350
            )

        standard = form.Controls.Item("optStandard")
        standard.OptionValue = 1

        # ------------------------------------------
        # STANDARD LABEL
        # ------------------------------------------

        standard_label = get_control(form, "lblStandardOption")

        if standard_label is None:
            standard_label = create_control(
                access, form, AC_LABEL, trip_page.Name,
                "lblStandardOption",
                3150, 3000, 1200, 350
            )

        standard_label = form.Controls.Item("lblStandardOption")
        standard_label.Caption = "Standard"

        # ------------------------------------------
        # VIP OPTION BUTTON
        # ------------------------------------------

        print("Preparing VIP option...")

        vip = get_control(form, "optVIP")

        if vip is None:
            vip = create_control(
                access, form, AC_OPTION_BUTTON, "optTravelClass",
                "optVIP", 1900, 150, 250, 350
            )

        vip = form.Controls.Item("optVIP")
        vip.OptionValue = 2

        # ------------------------------------------
        # VIP LABEL
        # ------------------------------------------

        vip_label = get_control(form, "lblVIPOption")

        if vip_label is None:
            vip_label = create_control(
                access, form, AC_LABEL, trip_page.Name,
                "lblVIPOption",
                4900, 3000, 1000, 350
            )

        vip_label = form.Controls.Item("lblVIPOption")
        vip_label.Caption = "VIP"

        print("TravelClass option group ready.")
        print("Standard = 1")
        print("VIP = 2")

        # ------------------------------------------
        # 3. PAID CHECKBOX
        # ------------------------------------------

        print("\nChecking Paid checkbox...")

        paid = get_control(form, "chkPaid")

        if paid is None:
            paid = create_control(
                access, form, AC_CHECKBOX, trip_page.Name,
                "chkPaid", 2700, 4050, 350, 350
            )

        paid = form.Controls.Item("chkPaid")
        paid.ControlSource = "Paid"
        paid.TripleState = False

        print("Paid checkbox ready.")

        # ------------------------------------------
        # 4. SAVE FORM
        # ------------------------------------------

        print("\nSaving frmBooking...")

        access.DoCmd.Save(AC_FORM, FORM_NAME)

        print("\n" + "=" * 55)
        print("STAGE 4 COMPLETED")
        print("=" * 55)

        print("Destination: Combo box")
        print("TravelClass: Option group")
        print("Standard value: 1")
        print("VIP value: 2")
        print("Paid: Checkbox")

        print("\nForm saved successfully.")

        input("\nPress Enter to close Microsoft Access...")

    except Exception as error:
        print("\nSPECIALISED CONTROL GENERATION FAILED")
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
    create_specialised_controls()
