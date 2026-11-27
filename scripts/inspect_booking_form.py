
import os
import win32com.client

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DATABASE_PATH = os.path.join(
    BASE_DIR,
    "data",
    "output",
    "TIC_Bookings.accdb"
)

access = None

try:
    access = win32com.client.DispatchEx("Access.Application")
    access.Visible = True

    access.OpenCurrentDatabase(DATABASE_PATH)

    access.DoCmd.OpenForm("frmBooking", 1)

    form = access.Forms.Item("frmBooking")

    print("\n" + "=" * 55)
    print("TIC BOOKINGS - FORM DIAGNOSTICS")
    print("=" * 55)

    print(f"\nForm: {form.Name}")
    print(f"Number of controls: {form.Controls.Count}")

    print("\nCONTROL INVENTORY:")

    for index in range(form.Controls.Count):
        control = form.Controls.Item(index)

        try:
            control_source = control.ControlSource
        except Exception:
            control_source = "(none)"

        try:
            control_type = control.ControlType
        except Exception:
            control_type = "(unknown)"

        print(
            f"{index + 1}. "
            f"Name: {control.Name} | "
            f"Type: {control_type} | "
            f"Source: {control_source}"
        )

    print("\nDiagnostic completed.")

    input("\nPress Enter to close Access...")

finally:
    if access is not None:
        try:
            access.CloseCurrentDatabase()
            access.Quit()
        except Exception:
            pass
