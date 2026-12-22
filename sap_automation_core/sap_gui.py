import os
import subprocess
import time
import sys

# Conditional import of win32com and pythoncom, since on non-Windows platforms they don't exist
# and we want the package to be importable and runnable in dry-run mode on macOS/Linux.
if sys.platform.startswith("win"):
    try:
        import win32com.client
        import pythoncom
    except ImportError:
        pass

class MockSapElement:
    def __init__(self, id_str):
        self.id_str = id_str
        self.text = ""
        self.caretPosition = 0

    def setFocus(self):
        pass

    def maximize(self):
        pass

    def press(self):
        pass

    def select(self):
        pass

    def pressToolbarContextButton(self, name):
        pass

    def selectContextMenuItem(self, name):
        pass

    def pressToolbarButton(self, name):
        pass

    def doubleClickCurrentCell(self):
        pass

    def setCurrentCell(self, row, col):
        pass

    def selectColumn(self, col):
        pass

    def sendVKey(self, key):
        pass


class MockSapSession:
    def findById(self, id_str):
        return MockSapElement(id_str)

    def maximize(self):
        pass

    def sendVKey(self, key):
        pass


class SapGui:
    def __init__(self, logger=None):
        self.logger = logger
        self.connection = None
        self.application = None
        self.session = None

    def log_info(self, msg):
        if self.logger:
            self.logger.info(msg)
        else:
            print(f"[INFO] {msg}")

    def login(self):
        """
        Generic method to start SAP GUI and log in.
        In a public PoC, this connects to the SAP GUI scripting interface.
        Uses environment variables for connection name, client, user, password.
        """
        if os.getenv("SAP_DRY_RUN", "False").lower() in ("true", "1", "t"):
            self.log_info("[DRY-RUN] SAP connection simulation started.")
            return

        if not sys.platform.startswith("win"):
            self.log_info("[WARNING] SAP GUI Scripting is only supported on Windows. Automatically activating DRY-RUN.")
            os.environ["SAP_DRY_RUN"] = "True"
            return

        self.log_info("Starting SAP GUI connection...")
        pythoncom.CoInitialize()
        
        sap_logon_path = os.getenv("SAP_LOGON_PATH", r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe")
        connection_name = os.getenv("SAP_CONNECTION_NAME", "ERP_PRODUCTION_SYSTEM")
        
        # Check if SAP Logon is running, if not, start it
        try:
            sap_g = win32com.client.GetObject("SAPGUI").GetScriptingEngine
            self.application = sap_g
        except Exception:
            self.log_info("SAP GUI is not running. Starting saplogon.exe...")
            if os.path.exists(sap_logon_path):
                subprocess.Popen(sap_logon_path)
                time.sleep(5)
            else:
                self.log_info(f"Warning: saplogon.exe not found at {sap_logon_path}. Make sure SAP Logon is open.")
            
            # Wait for SAP to start and attempt connection
            for attempt in range(10):
                try:
                    sap_g = win32com.client.GetObject("SAPGUI").GetScriptingEngine
                    self.application = sap_g
                    break
                except Exception:
                    time.sleep(2)
            else:
                raise RuntimeError("Could not connect to the SAP GUI scripting engine.")

        try:
            # Connect to connection name
            self.connection = self.application.OpenConnection(connection_name, True)
            self.session = self.connection.Children(0)
            self.log_info(f"Successfully connected to server: {connection_name}")
            
            # Perform login using env variables
            client = os.getenv("SAP_CLIENT", "100")
            user = os.getenv("SAP_USER", "DEMO_USER")
            password = os.getenv("SAP_PASSWORD", "")
            language = os.getenv("SAP_LANG", "PT")
            
            # Navigate login screen if not already logged in
            try:
                self.session.findById("wnd[0]/usr/txtRSYST-MANDT").text = client
                self.session.findById("wnd[0]/usr/txtRSYST-BNAME").text = user
                self.session.findById("wnd[0]/usr/pwdRSYST-BCODE").text = password
                self.session.findById("wnd[0]/usr/txtRSYST-LANGU").text = language
                self.session.findById("wnd[0]").sendVKey(0)  # Press Enter
                self.log_info("Logged into SAP.")
            except Exception as e:
                self.log_info(f"Warning when filling the login screen: {e}. You might already be logged in.")
        except Exception as e:
            self.log_info(f"Failed to perform automatic login: {e}. Assuming manual connection or existing session.")

    def abre_sessoes(self, num_sessions=5):
        """
        Creates up to num_sessions sessions.
        """
        if os.getenv("SAP_DRY_RUN", "False").lower() in ("true", "1", "t"):
            self.log_info(f"[DRY-RUN] Simulating opening of {num_sessions} SAP sessions.")
            return

        self.log_info(f"Ensuring at least {num_sessions} sessions are open...")
        if not self.connection:
            self.log_info("No active SAP connection to open sessions.")
            return
            
        current_sessions = self.connection.Children.Count
        self.log_info(f"Current active sessions: {current_sessions}")
        
        while current_sessions < num_sessions:
            try:
                # Create session from the first session (session 0)
                session = self.connection.Children(0)
                session.CreateSession()
                time.sleep(2)
                current_sessions = self.connection.Children.Count
            except Exception as e:
                self.log_info(f"Error creating new SAP session: {e}")
                break
        self.log_info(f"Total SAP sessions ready: {self.connection.Children.Count}")
