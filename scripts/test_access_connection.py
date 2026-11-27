
import win32com.client
import traceback


def test_access_connection():
    access = None

    try:
        print("=" * 50)
        print("TIC BOOKINGS - MICROSOFT ACCESS CONNECTION TEST")
        print("=" * 50)

        print("\nStarting Microsoft Access...")

        # Start a separate Microsoft Access instance
        access = win32com.client.DispatchEx("Access.Application")

        # Make Access visible
        access.Visible = True

        # Retrieve the installed Access version
        version = access.Version

        print("\nSUCCESS: Python connected to Microsoft Access!")
        print(f"Microsoft Access version: {version}")
        print("Access application is running.")

        input("\nPress Enter to close the Access test instance...")

    except Exception as error:
        print("\nCONNECTION FAILED!")
        print(f"Error: {error}")
        traceback.print_exc()

    finally:
        if access is not None:
            try:
                access.Quit()
                print("\nMicrosoft Access test instance closed.")
            except Exception:
                print(
                    "\nCould not close Access automatically. "
                    "Please close the test window manually."
                )


if __name__ == "__main__":
    test_access_connection()
