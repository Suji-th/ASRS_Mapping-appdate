#!/usr/bin/env python3
"""
ASRS Mapping System v1.0 - Complete Program (Corrected)
Automated Storage & Retrieval System Position Configuration Tool

Author: Sujith
Date: 2025-05-29
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import os
import sys
import time

# Excel operations
try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False
    print("Warning: openpyxl not available. Excel functionality disabled.")

# PLC communication
try:
    import snap7
    from snap7.util import get_int, set_int, get_real, set_real

    SNAP7_AVAILABLE = True

    # Define Areas class if not available
    try:
        from snap7.types import Areas
    except ImportError:
        class Areas:
            PE = 0x81
            PA = 0x82
            MK = 0x83
            DB = 0x84
            CT = 0x1C
            TM = 0x1D
except ImportError:
    SNAP7_AVAILABLE = False
    print("Warning: snap7 not available. PLC functionality disabled.")


class LoginWindow:
    """Login window with role-based authentication"""

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("ASRS System - Login")
        self.root.geometry("450x400")
        self.root.resizable(False, False)

        try:
            self.root.iconbitmap('icon.ico')
        except:
            pass

        self.center_window()

        # User database
        self.users = {
            "admin": {"password": "admin123", "role": "admin"},
            "administrator": {"password": "admin2024", "role": "admin"},
            "operator": {"password": "op123", "role": "operator"},
            "operator1": {"password": "op1_123", "role": "operator"},
            "operator2": {"password": "op2_123", "role": "operator"}
        }

        # Role permissions
        self.role_permissions = {
            "admin": {
                "can_read_plc": True,
                "can_write_plc": True,
                "can_read_all_plc": True,
                "can_export_excel": True,
                "can_import_excel": True,
                "can_save_data": True,
                "can_modify_mapping": True,
                "description": "Admin - Full Access"
            },
            "operator": {
                "can_read_plc": True,
                "can_write_plc": False,
                "can_read_all_plc": True,
                "can_export_excel": True,
                "can_import_excel": False,
                "can_save_data": False,
                "can_modify_mapping": False,
                "description": "Operator - Read Only"
            }
        }

        self.authenticated = False
        self.username = ""
        self.user_role = ""
        self.permissions = {}

        self.create_ui()

    def create_ui(self):
        """Create the login interface"""
        main_frame = ttk.Frame(self.root, padding="30")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Title
        ttk.Label(main_frame, text="ASRS Mapping System",
                  font=("Arial", 20, "bold"), foreground="#2E4057").pack(pady=(0, 10))
        ttk.Label(main_frame, text="Automated Storage & Retrieval System",
                  font=("Arial", 11), foreground="#6C7B7F").pack(pady=(0, 30))

        # Login form
        form_frame = ttk.LabelFrame(main_frame, text="User Authentication", padding="20")
        form_frame.pack(fill=tk.X, pady=(0, 20))

        ttk.Label(form_frame, text="Username:", font=("Arial", 10, "bold")).grid(
            row=0, column=0, sticky=tk.W, pady=8)
        self.username_entry = ttk.Entry(form_frame, width=25, font=("Arial", 10))
        self.username_entry.grid(row=0, column=1, padx=(10, 0), pady=8, sticky=tk.EW)

        ttk.Label(form_frame, text="Password:", font=("Arial", 10, "bold")).grid(
            row=1, column=0, sticky=tk.W, pady=8)
        self.password_entry = ttk.Entry(form_frame, width=25, show="*", font=("Arial", 10))
        self.password_entry.grid(row=1, column=1, padx=(10, 0), pady=8, sticky=tk.EW)

        form_frame.columnconfigure(1, weight=1)

        # Buttons
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(pady=20)

        ttk.Button(button_frame, text="Login", command=self.login, width=12).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="Cancel", command=self.cancel, width=12).pack(side=tk.LEFT)

        # Info panel
        info_frame = ttk.LabelFrame(main_frame, text="User Roles", padding="15")
        info_frame.pack(fill=tk.X)

        info_text = ("👨‍💼 Admin: Full system access (Read/Write/Export/Import/Save)\n"
                     "👤 Operator: Read-only access (Read/Export only)\n\n"
                     "🔑 Default Credentials:\n"
                     "   • admin / admin123\n"
                     "   • operator / op123")

        ttk.Label(info_frame, text=info_text, font=("Arial", 9), justify=tk.LEFT).pack()

        # Bind events
        self.root.bind('<Return>', lambda e: self.login())
        self.root.bind('<Escape>', lambda e: self.cancel())
        self.username_entry.focus()

    def center_window(self):
        """Center window on screen"""
        self.root.update_idletasks()
        width, height = 450, 400
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    def login(self):
        """Handle login attempt"""
        username = self.username_entry.get().strip()
        password = self.password_entry.get().strip()

        if not username or not password:
            messagebox.showerror("Login Error", "Please enter both username and password.")
            return

        if username in self.users:
            user_data = self.users[username]
            if user_data["password"] == password:
                self.authenticated = True
                self.username = username
                self.user_role = user_data["role"]
                self.permissions = self.role_permissions[self.user_role]

                role_emoji = "👨‍💼" if self.user_role == "admin" else "👤"
                access_info = ("✅ Full Access: Read, Write, Export, Import, Save"
                               if self.user_role == "admin"
                               else "👁️ Read-Only Access: Read and Export only")

                messagebox.showinfo("Login Successful",
                                    f"{role_emoji} Welcome, {username}!\n\n"
                                    f"Role: {self.user_role.title()}\n\n{access_info}")
                self.root.destroy()
                return
            else:
                messagebox.showerror("Authentication Failed", "Invalid password.")
                self.password_entry.delete(0, tk.END)
                self.password_entry.focus()
        else:
            messagebox.showerror("Authentication Failed", "Username not found.")
            self.password_entry.delete(0, tk.END)
            self.username_entry.focus()

    def cancel(self):
        """Handle cancel button"""
        if messagebox.askyesno("Exit", "Are you sure you want to exit?"):
            self.root.destroy()

    def show(self):
        """Show login window and return authentication info"""
        self.root.mainloop()
        return self.authenticated, self.username, self.user_role, self.permissions



class ASRSMappingSystem:
    """Main ASRS Mapping System application"""

    def detect_and_apply_scaling(self):
        """Detect screen size and apply appropriate scaling"""
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()

        print(f"Screen resolution: {screen_width}x{screen_height}")

        # Define scaling based on screen resolution
        if screen_width >= 2560:  # 4K or higher
            scale_factor = 1.4
            font_scale = 1.2
        elif screen_width >= 1920:  # Full HD
            scale_factor = 1.2
            font_scale = 1.1
        elif screen_width >= 1600:  # Standard HD
            scale_factor = 1.0
            font_scale = 1.0
        else:  # Lower resolution
            scale_factor = 0.9
            font_scale = 0.9

        # Apply scaling to window size
        base_width = 1600
        base_height = 900
        scaled_width = int(base_width * scale_factor)
        scaled_height = int(base_height * scale_factor)

        # Apply font scaling
        try:
            import tkinter.font as tkFont
            default_font = tkFont.nametofont("TkDefaultFont")
            default_font.configure(size=int(default_font['size'] * font_scale))

            # Apply to other common fonts
            for font_name in ["TkTextFont", "TkHeadingFont", "TkMenuFont"]:
                try:
                    font = tkFont.nametofont(font_name)
                    font.configure(size=int(font['size'] * font_scale))
                except:
                    pass
        except Exception as e:
            print(f"Could not apply font scaling: {e}")

        return scaled_width, scaled_height

    def __init__(self, root, username="User", user_role="operator", permissions=None):
        self.username = username
        self.user_role = user_role
        self.permissions = permissions or {}

        self.root = root
        self.root.title(f"ASRS Mapping System - {username} ({user_role.title()})")
        self.root.geometry("1600x900")
        self.root.resizable(True, True)

        try:
            self.root.iconbitmap('icon.ico')
        except:
            pass

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

        # PLC connection
        self.plc = None
        self.plc_connected = False

        # Stacker configurations with corrected structure from second program
        self.STACKER_CONFIGS = {
            "1A10": {"floors": 12, "channels": 20, "double_mapping": False, "plc_ip": "172.31.11.1"},
            "1B10": {"floors": 12, "channels": 20, "double_mapping": False, "plc_ip": "172.31.21.1"},
            "1C10": {"floors": 12, "channels": 20, "double_mapping": False, "plc_ip": "172.31.31.1"},

        }

        self.SIDES = ["Left", "Right"]
        self.current_stacker = "1A10"

        # Initialize data with corrected structure from second program
        self.mapping_data = self.initialize_mapping_data()

        # GUI variables
        self.selected_floor = tk.IntVar(value=1)
        self.selected_channel = tk.IntVar(value=1)
        self.selected_mapping_index = tk.IntVar(value=1)
        self.sync_lr = tk.BooleanVar(value=False)
        self.selected_stacker = tk.StringVar(value=self.current_stacker)

        # PLC DB variables
        self.plc_ip = tk.StringVar(value=self.STACKER_CONFIGS[self.current_stacker]["plc_ip"])
        self.plc_rack = tk.IntVar(value=0)
        self.plc_slot = tk.IntVar(value=1)
        self.db_right_travel_x = tk.IntVar(value=230)
        self.db_right_hoist_y = tk.IntVar(value=330)
        self.db_left_travel_x = tk.IntVar(value=220)
        self.db_left_hoist_y = tk.IntVar(value=320)

        # Create UI
        self.create_ui()
        self.load_mapping_data()
        self.update_stacker_selection()

    def get_stacker_data_type(self, stacker_id):
        """Get data type for stacker (INT or REAL)"""
        return "INT" if stacker_id in ["1D10", "1E10"] else "REAL"

    def format_value_for_stacker(self, value, stacker_id):
        """Format value according to stacker data type"""
        try:
            if self.get_stacker_data_type(stacker_id) == "INT":
                return str(int(float(value)))
            else:
                return f"{float(value):.1f}"
        except (ValueError, TypeError):
            return "0" if self.get_stacker_data_type(stacker_id) == "INT" else "0.0"

    def initialize_mapping_data(self):
        """Initialize the data structure for all stackers - CORRECTED VERSION"""
        data = {}

        for stacker_id, config in self.STACKER_CONFIGS.items():
            data[stacker_id] = {}

            for floor in range(1, config["floors"] + 1):
                data[stacker_id][floor] = {}

                for channel in range(1, config["channels"] + 1):
                    # Add some sample data for testing - will be replaced by actual PLC data
                    sample_right_travel = str(1000 + floor * 100 + channel)
                    sample_right_hoist = str(2000 + floor * 100 + channel)
                    sample_left_travel = str(1100 + floor * 100 + channel)
                    sample_left_hoist = str(2100 + floor * 100 + channel)

                    if config["double_mapping"]:
                        # Double mapping for 1A10 and 1B10
                        data[stacker_id][floor][channel] = {
                            0: {  # First mapping
                                "Left": {"Travel_X": sample_left_travel, "Hoist_Y": sample_left_hoist},
                                "Right": {"Travel_X": sample_right_travel, "Hoist_Y": sample_right_hoist}
                            },
                            1: {  # Second mapping
                                "Left": {"Travel_X": str(int(sample_left_travel) + 50),
                                         "Hoist_Y": str(int(sample_left_hoist) + 50)},
                                "Right": {"Travel_X": str(int(sample_right_travel) + 50),
                                          "Hoist_Y": str(int(sample_right_hoist) + 50)}
                            }
                        }
                    else:
                        # Single mapping for 1C10, 1D10, 1E10, 1F10
                        data[stacker_id][floor][channel] = {
                            "Left": {"Travel_X": sample_left_travel, "Hoist_Y": sample_left_hoist},
                            "Right": {"Travel_X": sample_right_travel, "Hoist_Y": sample_right_hoist}
                        }

        print("Initialized mapping data with sample values for testing")
        return data

    def get_current_config(self):
        """Get configuration for currently selected stacker"""
        return self.STACKER_CONFIGS[self.current_stacker]

    def create_ui(self):
        """Create the user interface - Enhanced with scrollable left panel"""
        style = ttk.Style()
        style.theme_use('clam')

        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.create_header(main_frame)

        content_frame = ttk.Frame(main_frame)
        content_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 0))

        # Create scrollable left panel
        left_panel_container = ttk.Frame(content_frame, width=400)
        left_panel_container.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        left_panel_container.pack_propagate(False)

        # Create canvas and scrollbar for left panel
        canvas = tk.Canvas(left_panel_container, width=380, highlightthickness=0)
        scrollbar = ttk.Scrollbar(left_panel_container, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)

        # Configure scrolling
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        # Pack canvas and scrollbar
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Bind mouse wheel to canvas
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def _bind_to_mousewheel(event):
            canvas.bind_all("<MouseWheel>", _on_mousewheel)

        def _unbind_from_mousewheel(event):
            canvas.unbind_all("<MouseWheel>")

        canvas.bind('<Enter>', _bind_to_mousewheel)
        canvas.bind('<Leave>', _unbind_from_mousewheel)

        # Create right panel (data display)
        right_panel = ttk.Frame(content_frame)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # Create control panels in the scrollable frame
        self.create_control_panels(scrollable_frame)
        self.create_data_display(right_panel)
        self.create_status_bar(main_frame)
        self.create_menu_bar()

        # Update scroll region after everything is created
        self.root.after(100, lambda: canvas.configure(scrollregion=canvas.bbox("all")))

    def create_header(self, parent):
        """Create header section"""
        header_frame = ttk.Frame(parent)
        header_frame.pack(fill=tk.X, pady=(0, 10))

        title_frame = ttk.Frame(header_frame)
        title_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ttk.Label(title_frame, text="ASRS Mapping System",
                  font=("Arial", 20, "bold"), foreground="#2E4057").pack(anchor=tk.W)
        ttk.Label(title_frame, text="Automated Storage & Retrieval System Configuration",
                  font=("Arial", 10), foreground="#6C7B7F").pack(anchor=tk.W)

        user_frame = ttk.LabelFrame(header_frame, text="User Session", padding="10")
        user_frame.pack(side=tk.RIGHT, padx=(10, 0))

        role_emoji = "👨‍💼" if self.user_role == "admin" else "👤"
        user_info = f"{role_emoji} {self.username}\nRole: {self.user_role.title()}"
        ttk.Label(user_frame, text=user_info, font=("Arial", 9, "bold")).pack()

        ttk.Button(user_frame, text="Logout", command=self.logout, width=10).pack(pady=(5, 0))

        # Add simple logo
        self.add_simple_logo(header_frame)

    def add_simple_logo(self, parent_frame):
        """Add simple logo or text"""
        try:
            logo_image = tk.PhotoImage(file="logo.png")
            logo_label = ttk.Label(parent_frame, image=logo_image)
            logo_label.image = logo_image
            logo_label.pack(side=tk.RIGHT, padx=10)
        except Exception as e:
            ttk.Label(parent_frame, text="LOGO", font=("Arial", 12, "bold")).pack(side=tk.RIGHT, padx=10)

    def create_control_panels(self, parent):
        """Create control panels"""
        # Stacker selection
        stacker_frame = ttk.LabelFrame(parent, text="Stacker Selection", padding="10")
        stacker_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(stacker_frame, text="Select Stacker:", font=("Arial", 10, "bold")).grid(
            row=0, column=0, padx=5, pady=5, sticky=tk.W)

        stacker_combo = ttk.Combobox(stacker_frame, textvariable=self.selected_stacker,
                                     values=list(self.STACKER_CONFIGS.keys()), state="readonly", width=10)
        stacker_combo.grid(row=0, column=1, padx=5, pady=5, sticky=tk.W)
        stacker_combo.bind("<<ComboboxSelected>>", self.on_stacker_change)

        # Display stacker info
        self.stacker_info_label = ttk.Label(stacker_frame, text="", foreground="blue")
        self.stacker_info_label.grid(row=1, column=0, columnspan=2, padx=5, pady=5, sticky=tk.W)

        # Position input
        pos_frame = ttk.LabelFrame(parent, text="Position Input", padding="10")
        pos_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(pos_frame, text="FLOOR No:", font=("Arial", 9, "bold")).grid(
            row=0, column=0, sticky=tk.W, pady=2)
        self.floor_combo = ttk.Combobox(pos_frame, textvariable=self.selected_floor, width=4)
        self.floor_combo.grid(row=0, column=1, padx=(0,1), pady=2, sticky=tk.W)
        self.floor_combo.bind("<<ComboboxSelected>>", self.update_current_values_display)

        ttk.Label(pos_frame, text="CHANNEL No:", font=("Arial", 9, "bold")).grid(
            row=0, column=2, sticky=tk.W, pady=2)
        self.channel_combo = ttk.Combobox(pos_frame, textvariable=self.selected_channel, width=4)
        self.channel_combo.grid(row=0, column=3, padx=(0,1), pady=2, sticky=tk.W)
        self.channel_combo.bind("<<ComboboxSelected>>", self.update_current_values_display)

        # Mapping index (only for double mapping stackers)
        ttk.Label(pos_frame, text="Mapping:", font=("Arial", 9, "bold")).grid(
            row=1, column=0, sticky=tk.W, pady=2)
        self.mapping_combo = ttk.Combobox(pos_frame, textvariable=self.selected_mapping_index, width=4)
        self.mapping_combo.grid(row=1, column=1, padx=(0,1), pady=2, sticky=tk.W)
        self.mapping_combo.bind("<<ComboboxSelected>>", self.update_current_values_display)

        # Sync checkbox
        sync_check = ttk.Checkbutton(pos_frame, text="Sync LEFT and RIGHT sides", variable=self.sync_lr)
        sync_check.grid(row=1, column=2, columnspan=2, padx=(0,1), pady=2, sticky=tk.W)

        # Values UI
        self.create_values_ui(pos_frame)

        # PLC panel
        if SNAP7_AVAILABLE:
            self.create_plc_panel(parent)

        # Action buttons
        self.create_action_buttons(parent)

    def create_values_ui(self, parent_frame):
        """Create values input interface - Compact version with checkbox in header"""
        # Create the main frame with custom header
        values_container = ttk.Frame(parent_frame)
        values_container.grid(row=8, column=0, columnspan=6, padx=5, pady=10, sticky=tk.EW)

        # Create header frame for title and checkbox
        header_frame = ttk.Frame(values_container)
        header_frame.pack(fill=tk.X, pady=(0, 5))

        # Title label
        title_label = ttk.Label(header_frame, text="Position Values", font=("Arial", 9, "bold"))
        title_label.pack(side=tk.LEFT)

        # Add checkbox for double mapping auto-update
        self.update_both_mappings = tk.BooleanVar(value=True)
        self.both_mappings_check = ttk.Checkbutton(header_frame,
                                                   text="Auto-update both mappings (1A10/1B10)",
                                                   variable=self.update_both_mappings)
        self.both_mappings_check.pack(side=tk.RIGHT)

        # Create the main values frame (like the original LabelFrame content)
        values_main_frame = ttk.Frame(values_container, relief="groove", borderwidth=2, padding="10")
        values_main_frame.pack(fill=tk.BOTH, expand=True)

        # Column headers
        ttk.Label(values_main_frame, text="RIGHT", font=("Arial", 10, "bold")).grid(
            row=0, column=1, columnspan=2, padx=5, pady=2)
        ttk.Label(values_main_frame, text="LEFT", font=("Arial", 10, "bold")).grid(
            row=0, column=3, columnspan=2, padx=5, pady=2)

        ttk.Label(values_main_frame, text="Travel_X", font=("Arial", 9, "bold")).grid(
            row=1, column=1, padx=5, pady=2)
        ttk.Label(values_main_frame, text="Hoist_Y", font=("Arial", 9, "bold")).grid(
            row=1, column=2, padx=5, pady=2)
        ttk.Label(values_main_frame, text="Travel_X", font=("Arial", 9, "bold")).grid(
            row=1, column=3, padx=5, pady=2)
        ttk.Label(values_main_frame, text="Hoist_Y", font=("Arial", 9, "bold")).grid(
            row=1, column=4, padx=5, pady=2)

        # Current values
        ttk.Label(values_main_frame, text="Current:").grid(row=2, column=0, padx=5, pady=5, sticky=tk.W)

        self.right_travel_x_current = ttk.Label(values_main_frame, text="0", width=8,
                                                background="#f0f0f0", relief="sunken", anchor="center")
        self.right_travel_x_current.grid(row=2, column=1, padx=5, pady=5)

        self.right_hoist_y_current = ttk.Label(values_main_frame, text="0", width=8,
                                               background="#f0f0f0", relief="sunken", anchor="center")
        self.right_hoist_y_current.grid(row=2, column=2, padx=5, pady=5)

        self.left_travel_x_current = ttk.Label(values_main_frame, text="0", width=8,
                                               background="#f0f0f0", relief="sunken", anchor="center")
        self.left_travel_x_current.grid(row=2, column=3, padx=5, pady=5)

        self.left_hoist_y_current = ttk.Label(values_main_frame, text="0", width=8,
                                              background="#f0f0f0", relief="sunken", anchor="center")
        self.left_hoist_y_current.grid(row=2, column=4, padx=5, pady=5)

        # New value inputs
        ttk.Label(values_main_frame, text="New:").grid(row=3, column=0, padx=5, pady=5, sticky=tk.W)

        self.right_travel_x_new = ttk.Entry(values_main_frame, width=8)
        self.right_travel_x_new.grid(row=3, column=1, padx=5, pady=5)

        self.right_hoist_y_new = ttk.Entry(values_main_frame, width=8)
        self.right_hoist_y_new.grid(row=3, column=2, padx=5, pady=5)

        self.left_travel_x_new = ttk.Entry(values_main_frame, width=8)
        self.left_travel_x_new.grid(row=3, column=3, padx=5, pady=5)

        self.left_hoist_y_new = ttk.Entry(values_main_frame, width=8)
        self.left_hoist_y_new.grid(row=3, column=4, padx=5, pady=5)

        # Always show Update button - check permissions inside the function
        self.update_button = ttk.Button(values_main_frame, text="Update Values", command=self.update_mapping)
        self.update_button.grid(row=4, column=4, padx=5, pady=5)

        # Status message
        self.status_message = ttk.Label(values_main_frame, text="", foreground="blue")
        self.status_message.grid(row=4, column=0, columnspan=7, padx=5, pady=5, sticky=tk.W)

    def create_action_buttons(self, parent):
        """Create action buttons - Reorganized with 3-column layout"""
        action_frame = ttk.LabelFrame(parent, text="Actions", padding="10")
        action_frame.pack(fill=tk.X, pady=(0, 10))

        # Create main grid container
        main_grid = ttk.Frame(action_frame)
        main_grid.pack(fill=tk.X)

        # Configure column weights for equal distribution
        main_grid.columnconfigure(0, weight=1)
        main_grid.columnconfigure(1, weight=1)
        main_grid.columnconfigure(2, weight=1)

        # Column 1: PLC Operations
        plc_frame = ttk.Frame(main_grid)
        plc_frame.grid(row=0, column=0, padx=(0, 5), sticky="ew")

        if self.permissions.get("can_read_plc", False):
            ttk.Button(plc_frame, text="Read from PLC", command=self.read_from_plc,
                       width=16).pack(fill=tk.X, pady=(0, 2))

            if self.permissions.get("can_read_all_plc", False):
                ttk.Button(plc_frame, text="Read All", command=self.read_all_from_plc,
                           width=16).pack(fill=tk.X, pady=(0, 2))

        if self.permissions.get("can_write_plc", False):
            ttk.Button(plc_frame, text="Write to PLC", command=self.write_to_plc,
                       width=16).pack(fill=tk.X, pady=(0, 2))
            ttk.Button(plc_frame, text="Write All to PLC", command=self.write_all_to_plc,  # NEW button
                       width=16).pack(fill=tk.X, pady=(0, 2))

        # Column 2: File Operations
        file_frame = ttk.Frame(main_grid)
        file_frame.grid(row=0, column=1, padx=(2, 2), sticky="ew")

        if self.permissions.get("can_export_excel", False):
            ttk.Button(file_frame, text="Export Excel", command=self.export_to_excel,
                       width=16).pack(fill=tk.X, pady=(0, 2))

        if self.permissions.get("can_import_excel", False):
            ttk.Button(file_frame, text="Import Excel", command=self.import_from_excel,
                       width=16).pack(fill=tk.X, pady=(0, 2))

        # Column 3: Data Operations
        data_frame = ttk.Frame(main_grid)
        data_frame.grid(row=0, column=2, padx=(5, 0), sticky="ew")

        if self.permissions.get("can_save_data", False):
            ttk.Button(data_frame, text="Save Data", command=self.save_mapping_data,
                       width=16).pack(fill=tk.X, pady=(0, 2))

        ttk.Button(data_frame, text="Load Data", command=self.load_mapping_data,
                   width=16).pack(fill=tk.X, pady=(0, 2))
    def create_plc_panel(self, parent):
        """Create PLC connection panel"""
        plc_frame = ttk.LabelFrame(parent, text="PLC Connection", padding="10")
        plc_frame.pack(fill=tk.X, pady=(0, 10))

        # Connection parameters - First row
        ttk.Label(plc_frame, text="PLC IP:").grid(row=0, column=0, padx=2, pady=5, sticky=tk.W)
        self.plc_ip_entry = ttk.Entry(plc_frame, textvariable=self.plc_ip, width=11, state="readonly")
        self.plc_ip_entry.grid(row=0, column=1, padx=(0, 5), pady=2, sticky=tk.W)

        ttk.Label(plc_frame, text="Rack:").grid(row=0, column=2, padx=1, pady=5, sticky=tk.W)
        ttk.Entry(plc_frame, textvariable=self.plc_rack, width=2).grid(row=0, column=3, padx=(0, 5), pady=5,
                                                                       sticky=tk.W)

        ttk.Label(plc_frame, text="Slot:").grid(row=0, column=4, padx=2, pady=5, sticky=tk.W)
        ttk.Entry(plc_frame, textvariable=self.plc_slot, width=2).grid(row=0, column=5, padx=(0, 10), pady=5,
                                                                       sticky=tk.W)

        # Connection status
        self.connection_label = ttk.Label(plc_frame, text="Not Connected", foreground="red")
        self.connection_label.grid(row=3, column=0, padx=5, pady=5, sticky=tk.W)

        # DB numbers - Second row
        ttk.Label(plc_frame, text="DB Numbers:").grid(row=1, column=0, padx=2, pady=5, sticky=tk.W)

        # RIGHT side DBs
        ttk.Label(plc_frame, text="R-Travel_X DB:").grid(row=1, column=1, padx=1, pady=5, sticky=tk.W)
        ttk.Entry(plc_frame, textvariable=self.db_right_travel_x, width=5).grid(row=1, column=2, padx=(0, 5), pady=5,
                                                                                sticky=tk.W)

        ttk.Label(plc_frame, text="R-Hoist_Y DB:").grid(row=1, column=3, padx=2, pady=5, sticky=tk.W)
        ttk.Entry(plc_frame, textvariable=self.db_right_hoist_y, width=5).grid(row=1, column=4, padx=(0, 10), pady=5,
                                                                               sticky=tk.W)

        # LEFT side DBs - Third row
        ttk.Label(plc_frame, text="L-Travel_X DB:").grid(row=2, column=1, padx=1, pady=5, sticky=tk.W)
        ttk.Entry(plc_frame, textvariable=self.db_left_travel_x, width=5).grid(row=2, column=2, padx=(0, 5), pady=5,
                                                                               sticky=tk.W)

        ttk.Label(plc_frame, text="L-Hoist_Y DB:").grid(row=2, column=3, padx=2, pady=5, sticky=tk.W)
        ttk.Entry(plc_frame, textvariable=self.db_left_hoist_y, width=5).grid(row=2, column=4, padx=(0, 10), pady=5,
                                                                              sticky=tk.W)

        # Buttons - Fourth row
        self.connect_button = ttk.Button(plc_frame, text="Connect to PLC", command=self.connect_to_plc)
        self.connect_button.grid(row=3, column=1, columnspan=2, pady=10)

        self.disconnect_btn = ttk.Button(plc_frame, text="Disconnect", command=self.disconnect_plc, state=tk.DISABLED)
        self.disconnect_btn.grid(row=3, column=3, columnspan=2, pady=10)

    def create_action_buttons(self, parent):
        """Create action buttons - Reorganized with 3-column layout"""
        action_frame = ttk.LabelFrame(parent, text="Actions", padding="10")
        action_frame.pack(fill=tk.X, pady=(0, 10))

        # Create main grid container
        main_grid = ttk.Frame(action_frame)
        main_grid.pack(fill=tk.X)

        # Configure column weights for equal distribution
        main_grid.columnconfigure(0, weight=1)
        main_grid.columnconfigure(1, weight=1)
        main_grid.columnconfigure(2, weight=1)

        # Column 1: PLC Operations
        plc_frame = ttk.Frame(main_grid)
        plc_frame.grid(row=0, column=0, padx=(0, 5), sticky="ew")

        if self.permissions.get("can_read_plc", False):
            ttk.Button(plc_frame, text="Read from PLC", command=self.read_from_plc,
                       width=16).pack(fill=tk.X, pady=(0, 2))

            if self.permissions.get("can_read_all_plc", False):
                ttk.Button(plc_frame, text="Read All", command=self.read_all_from_plc,
                           width=16).pack(fill=tk.X, pady=(0, 2))

        if self.permissions.get("can_write_plc", False):
            ttk.Button(plc_frame, text="Write to PLC", command=self.write_to_plc,
                       width=16).pack(fill=tk.X, pady=(0, 2))
        if self.permissions.get("can_write_plc", False):

            ttk.Button(plc_frame, text="Write All to PLC", command=self.write_all_to_plc,
                       width=16).pack(fill=tk.X, pady=(0, 2))
        # Column 2: File Operations
        file_frame = ttk.Frame(main_grid)
        file_frame.grid(row=0, column=1, padx=(2, 2), sticky="ew")

        if self.permissions.get("can_export_excel", False):
            ttk.Button(file_frame, text="Export Excel", command=self.export_to_excel,
                       width=16).pack(fill=tk.X, pady=(0, 2))

        if self.permissions.get("can_import_excel", False):
            ttk.Button(file_frame, text="Import Excel", command=self.import_from_excel,
                       width=16).pack(fill=tk.X, pady=(0, 2))

        # Column 3: Data Operations
        data_frame = ttk.Frame(main_grid)
        data_frame.grid(row=0, column=2, padx=(5, 0), sticky="ew")

        if self.permissions.get("can_save_data", False):
            ttk.Button(data_frame, text="Save Data", command=self.save_mapping_data,
                       width=16).pack(fill=tk.X, pady=(0, 2))

        ttk.Button(data_frame, text="Load Data", command=self.load_mapping_data,
                   width=16).pack(fill=tk.X, pady=(0, 2))

    def create_data_display(self, parent):
        """Create data display panel"""
        display_frame = ttk.LabelFrame(parent, text="Mapping Data", padding="10")
        display_frame.pack(fill=tk.BOTH, expand=True)

        # Add info label to show current stacker configuration
        info_frame = ttk.Frame(display_frame)
        info_frame.pack(fill=tk.X, pady=(0, 10))

        self.data_info_label = ttk.Label(info_frame, text="", font=("Arial", 9, "italic"), foreground="blue")
        self.data_info_label.pack(anchor=tk.W)

        tree_frame = ttk.Frame(display_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        # Create scrollbars
        v_scroll = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL)
        h_scroll = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL)

        # Create treeview
        self.mapping_tree = ttk.Treeview(tree_frame, show="headings",
                                         yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        # Configure scrollbars
        v_scroll.config(command=self.mapping_tree.yview)
        h_scroll.config(command=self.mapping_tree.xview)

        # Pack everything
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        h_scroll.pack(side=tk.BOTTOM, fill=tk.X)
        self.mapping_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Bind selection
        self.mapping_tree.bind("<<TreeviewSelect>>", self.on_treeview_select)

    def create_status_bar(self, parent):
        """Create status bar"""
        status_frame = ttk.Frame(parent)
        status_frame.pack(fill=tk.X, pady=(10, 0))

        self.status_label = ttk.Label(status_frame, text="Ready", relief=tk.SUNKEN, anchor=tk.W)
        self.status_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

        self.conn_status_label = ttk.Label(status_frame, text="PLC: Disconnected",
                                           relief=tk.SUNKEN, anchor=tk.CENTER, width=20)
        self.conn_status_label.pack(side=tk.RIGHT)

    def create_menu_bar(self):
        """Create menu bar"""
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)

        # File menu
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="File", menu=file_menu)

        if self.permissions.get("can_export_excel", False):
            file_menu.add_command(label="Export Excel...", command=self.export_to_excel)
        if self.permissions.get("can_import_excel", False):
            file_menu.add_command(label="Import Excel...", command=self.import_from_excel)

        file_menu.add_separator()
        if self.permissions.get("can_save_data", False):
            file_menu.add_command(label="Save Data", command=self.save_mapping_data)
        file_menu.add_command(label="Load Data", command=self.load_mapping_data)
        file_menu.add_separator()
        file_menu.add_command(label="Logout", command=self.logout)
        file_menu.add_command(label="Exit", command=self.on_closing)

        # PLC menu
        if SNAP7_AVAILABLE:
            plc_menu = tk.Menu(menubar, tearoff=0)
            menubar.add_cascade(label="PLC", menu=plc_menu)

            plc_menu.add_command(label="Connect", command=self.connect_to_plc)
            plc_menu.add_command(label="Disconnect", command=self.disconnect_plc)
            plc_menu.add_separator()

            if self.permissions.get("can_read_plc", False):
                plc_menu.add_command(label="Read Current Position", command=self.read_from_plc)
            if self.permissions.get("can_read_all_plc", False):
                plc_menu.add_command(label="Read All Positions", command=self.read_all_from_plc)

            if self.permissions.get("can_write_plc", False):
                plc_menu.add_separator()
                plc_menu.add_command(label="Write Current Position", command=self.write_to_plc)

        # Help menu
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Help", menu=help_menu)
        help_menu.add_command(label="User Guide", command=self.show_help)
        help_menu.add_command(label="About", command=self.show_about)

    # Event Handlers
    def on_stacker_change(self, event=None):
        """Handle stacker selection change"""
        self.current_stacker = self.selected_stacker.get()
        self.update_stacker_selection()

    def update_stacker_selection(self):
        """Update UI based on selected stacker"""
        config = self.get_current_config()

        # Update PLC IP automatically
        self.plc_ip.set(config["plc_ip"])

        # Update stacker info including PLC IP
        mapping_type = "Double Mapping" if config["double_mapping"] else "Single Mapping"
        info_text = f"Floors: {config['floors']}, Channels: {config['channels']}, Type: {mapping_type}, PLC IP: {config['plc_ip']}"
        self.stacker_info_label.config(text=info_text)

        # Disconnect from current PLC if connected
        if self.plc_connected:
            self.disconnect_plc()

        # Update combo values
        self.floor_combo['values'] = list(range(1, config["floors"] + 1))
        self.selected_floor.set(1)
        self.channel_combo['values'] = list(range(1, config["channels"] + 1))
        self.selected_channel.set(1)

        # Update mapping combo based on double mapping or not
        if config["double_mapping"]:
            self.mapping_combo['values'] = [1, 2]
            self.mapping_combo.config(state="normal")
            self.selected_mapping_index.set(1)
        else:
            self.mapping_combo['values'] = [1]
            self.mapping_combo.config(state="disabled")
            self.selected_mapping_index.set(1)

        # Update treeview
        self.update_treeview_columns()
        self.populate_treeview()
        self.update_current_values_display()

        # Update data info label
        if config["double_mapping"]:
            total_mappings = config["floors"] * config["channels"] * 2
            info_text = f"Stacker {self.current_stacker} | Double Mapping: Each channel has 2 mappings | Total Mappings: {total_mappings}"
        else:
            total_mappings = config["floors"] * config["channels"]
            info_text = f"Stacker {self.current_stacker} | Single Mapping: One mapping per channel | Total Mappings: {total_mappings}"

        self.data_info_label.config(text=info_text)

    def update_treeview_columns(self):
        """Update treeview columns based on stacker configuration"""
        config = self.get_current_config()

        if config["double_mapping"]:
            columns = ["floor", "channel", "mapping", "right_travel_x", "right_hoist_y", "left_travel_x",
                       "left_hoist_y"]
            headings = ["FLOOR No", "CHANNEL No", "Mapping", "RIGHT Travel_X", "RIGHT Hoist_Y", "LEFT Travel_X",
                        "LEFT Hoist_Y"]
            widths = [70, 90, 70, 110, 110, 110, 110]
        else:
            columns = ["floor", "channel", "right_travel_x", "right_hoist_y", "left_travel_x", "left_hoist_y"]
            headings = ["FLOOR No", "CHANNEL No", "RIGHT Travel_X", "RIGHT Hoist_Y", "LEFT Travel_X", "LEFT Hoist_Y"]
            widths = [70, 90, 110, 110, 110, 110]

        # Configure treeview
        self.mapping_tree["columns"] = columns

        for i, (col, heading, width) in enumerate(zip(columns, headings, widths)):
            self.mapping_tree.heading(col, text=heading)
            self.mapping_tree.column(col, width=width, anchor=tk.CENTER)

    def populate_treeview(self):
        """Populate treeview with mapping data for current stacker"""
        # Clear existing items
        for item in self.mapping_tree.get_children():
            self.mapping_tree.delete(item)

        config = self.get_current_config()
        stacker_data = self.mapping_data[self.current_stacker]

        # Add all mapping entries
        for floor in range(1, config["floors"] + 1):
            for channel in range(1, config["channels"] + 1):
                if config["double_mapping"]:
                    # Double mapping
                    for idx in [0, 1]:
                        mapping_data = stacker_data[floor][channel][idx]
                        right_travel_x = mapping_data["Right"]["Travel_X"]
                        right_hoist_y = mapping_data["Right"]["Hoist_Y"]
                        left_travel_x = mapping_data["Left"]["Travel_X"]
                        left_hoist_y = mapping_data["Left"]["Hoist_Y"]

                        self.mapping_tree.insert("", "end", values=(
                            floor, channel, idx + 1,
                            right_travel_x, right_hoist_y,
                            left_travel_x, left_hoist_y
                        ))
                else:
                    # Single mapping
                    mapping_data = stacker_data[floor][channel]
                    right_travel_x = mapping_data["Right"]["Travel_X"]
                    right_hoist_y = mapping_data["Right"]["Hoist_Y"]
                    left_travel_x = mapping_data["Left"]["Travel_X"]
                    left_hoist_y = mapping_data["Left"]["Hoist_Y"]

                    self.mapping_tree.insert("", "end", values=(
                        floor, channel,
                        right_travel_x, right_hoist_y,
                        left_travel_x, left_hoist_y
                    ))

    def update_current_values_display(self, event=None):
        """Update the display of current values based on selection"""
        floor = self.selected_floor.get()
        channel = self.selected_channel.get()
        config = self.get_current_config()

        try:
            stacker_data = self.mapping_data[self.current_stacker]

            if config["double_mapping"]:
                idx = self.selected_mapping_index.get() - 1
                mapping_data = stacker_data[floor][channel][idx]
            else:
                mapping_data = stacker_data[floor][channel]

            # Update display labels with actual values
            right_travel_x = mapping_data["Right"]["Travel_X"]
            right_hoist_y = mapping_data["Right"]["Hoist_Y"]
            left_travel_x = mapping_data["Left"]["Travel_X"]
            left_hoist_y = mapping_data["Left"]["Hoist_Y"]

            self.right_travel_x_current.config(text=right_travel_x)
            self.right_hoist_y_current.config(text=right_hoist_y)
            self.left_travel_x_current.config(text=left_travel_x)
            self.left_hoist_y_current.config(text=left_hoist_y)

            # Clear status message
            self.status_message.config(text="")

            # Debug print to check values
            print(f"Displaying values - Floor: {floor}, Channel: {channel}")
            print(f"Right: Travel_X={right_travel_x}, Hoist_Y={right_hoist_y}")
            print(f"Left: Travel_X={left_travel_x}, Hoist_Y={left_hoist_y}")

        except (KeyError, IndexError) as e:
            # Set default values if no data exists
            self.right_travel_x_current.config(text="0")
            self.right_hoist_y_current.config(text="0")
            self.left_travel_x_current.config(text="0")
            self.left_hoist_y_current.config(text="0")
            self.status_message.config(text=f"No data for {self.current_stacker} Floor {floor}, Channel {channel}",
                                       foreground="red")
            print(f"Error displaying values: {e}")

    def on_treeview_select(self, event):
        """Handle treeview selection"""
        selection = self.mapping_tree.selection()
        if selection:
            item = self.mapping_tree.item(selection[0])
            values = item['values']
            config = self.get_current_config()

            if config["double_mapping"] and len(values) >= 7:
                self.selected_floor.set(values[0])
                self.selected_channel.set(values[1])
                self.selected_mapping_index.set(values[2])
            elif not config["double_mapping"] and len(values) >= 6:
                self.selected_floor.set(values[0])
                self.selected_channel.set(values[1])

            # Update current values display
            self.update_current_values_display()
            # Clear new value entries
            self.clear_new_value_entries()

    def clear_new_value_entries(self):
        """Clear all new value entry fields"""
        self.right_travel_x_new.delete(0, tk.END)
        self.right_hoist_y_new.delete(0, tk.END)
        self.left_travel_x_new.delete(0, tk.END)
        self.left_hoist_y_new.delete(0, tk.END)

    def update_mapping(self):
        """Update the mapping with new values - Enhanced version with user choice for double mapping"""
        # Check permissions first
        if not self.permissions.get("can_modify_mapping", False):
            messagebox.showerror("Access Denied", "You don't have permission to modify mapping data")
            return

        floor = self.selected_floor.get()
        channel = self.selected_channel.get()
        config = self.get_current_config()

        # Get new values from entries
        new_right_travel_x = self.right_travel_x_new.get().strip()
        new_right_hoist_y = self.right_hoist_y_new.get().strip()
        new_left_travel_x = self.left_travel_x_new.get().strip()
        new_left_hoist_y = self.left_hoist_y_new.get().strip()

        # Check if at least one value is provided
        if not (new_right_travel_x or new_right_hoist_y or new_left_travel_x or new_left_hoist_y):
            self.status_message.config(text="Please enter at least one new value", foreground="red")
            return

        try:
            stacker_data = self.mapping_data[self.current_stacker]

            # For double mapping stackers, ask user if they want to update both mappings
            update_both_mappings = False
            if config["double_mapping"]:
                current_mapping = self.selected_mapping_index.get()
                result = messagebox.askyesnocancel(
                    "Update Mappings",
                    f"You are updating {self.current_stacker} Floor {floor}, Channel {channel}\n\n"
                    f"Current selection: Mapping {current_mapping}\n\n"
                    f"Do you want to update:\n"
                    f"• YES: Both Mapping 1 and Mapping 2 (same values)\n"
                    f"• NO: Only Mapping {current_mapping}\n"
                    f"• CANCEL: Cancel operation"
                )

                if result is None:  # User clicked Cancel
                    return
                elif result is True:  # User clicked Yes (update both)
                    update_both_mappings = True
                else:  # User clicked No (update only current)
                    update_both_mappings = False

            # Handle synchronization between LEFT and RIGHT sides for Travel_X
            if new_right_travel_x and self.sync_lr.get():
                new_left_travel_x = new_right_travel_x
                self.left_travel_x_new.delete(0, tk.END)
                self.left_travel_x_new.insert(0, new_right_travel_x)
            elif new_left_travel_x and self.sync_lr.get():
                new_right_travel_x = new_left_travel_x
                self.right_travel_x_new.delete(0, tk.END)
                self.right_travel_x_new.insert(0, new_left_travel_x)

            if config["double_mapping"]:
                if update_both_mappings:
                    # Update both Mapping 1 and Mapping 2
                    updated_mappings = []

                    for idx in [0, 1]:  # Update both mapping indices
                        current_data = stacker_data[floor][channel][idx]

                        # Create updated mapping data
                        updated_data = {
                            "Right": {
                                "Travel_X": new_right_travel_x if new_right_travel_x else current_data["Right"][
                                    "Travel_X"],
                                "Hoist_Y": new_right_hoist_y if new_right_hoist_y else current_data["Right"]["Hoist_Y"]
                            },
                            "Left": {
                                "Travel_X": new_left_travel_x if new_left_travel_x else current_data["Left"][
                                    "Travel_X"],
                                "Hoist_Y": new_left_hoist_y if new_left_hoist_y else current_data["Left"]["Hoist_Y"]
                            }
                        }

                        # Update the mapping data
                        stacker_data[floor][channel][idx] = updated_data
                        updated_mappings.append(f"Mapping {idx + 1}")

                    status_text = f"Updated {self.current_stacker} Floor {floor}, Channel {channel} - Both {' and '.join(updated_mappings)}"

                else:
                    # Update only the currently selected mapping
                    idx = self.selected_mapping_index.get() - 1
                    current_data = stacker_data[floor][channel][idx]

                    # Create updated mapping data
                    updated_data = {
                        "Right": {
                            "Travel_X": new_right_travel_x if new_right_travel_x else current_data["Right"]["Travel_X"],
                            "Hoist_Y": new_right_hoist_y if new_right_hoist_y else current_data["Right"]["Hoist_Y"]
                        },
                        "Left": {
                            "Travel_X": new_left_travel_x if new_left_travel_x else current_data["Left"]["Travel_X"],
                            "Hoist_Y": new_left_hoist_y if new_left_hoist_y else current_data["Left"]["Hoist_Y"]
                        }
                    }

                    # Update the mapping data
                    stacker_data[floor][channel][idx] = updated_data
                    status_text = f"Updated {self.current_stacker} Floor {floor}, Channel {channel}, Mapping {idx + 1}"

            else:
                # Single mapping for other stackers
                current_data = stacker_data[floor][channel]

                # Create updated mapping data
                updated_data = {
                    "Right": {
                        "Travel_X": new_right_travel_x if new_right_travel_x else current_data["Right"]["Travel_X"],
                        "Hoist_Y": new_right_hoist_y if new_right_hoist_y else current_data["Right"]["Hoist_Y"]
                    },
                    "Left": {
                        "Travel_X": new_left_travel_x if new_left_travel_x else current_data["Left"]["Travel_X"],
                        "Hoist_Y": new_left_hoist_y if new_left_hoist_y else current_data["Left"]["Hoist_Y"]
                    }
                }

                # Update the mapping data
                stacker_data[floor][channel] = updated_data
                status_text = f"Updated {self.current_stacker} Floor {floor}, Channel {channel}"

            # Update displays
            self.update_current_values_display()
            self.populate_treeview()

            # Clear new value entries
            self.clear_new_value_entries()

            self.status_message.config(text=status_text, foreground="green")

            # Show confirmation message
            if config["double_mapping"] and update_both_mappings:
                messagebox.showinfo("Update Complete",
                                    f"✅ Successfully updated both mappings!\n\n"
                                    f"Stacker: {self.current_stacker}\n"
                                    f"Floor: {floor}, Channel: {channel}\n"
                                    f"Updated: Mapping 1 and Mapping 2\n\n"
                                    f"Both mappings now have the same values.")

        except (KeyError, IndexError) as e:
            self.status_message.config(text=f"Error updating mapping: {e}", foreground="red")

        floor = self.selected_floor.get()
        channel = self.selected_channel.get()
        config = self.get_current_config()

        # Get new values from entries
        new_right_travel_x = self.right_travel_x_new.get().strip()
        new_right_hoist_y = self.right_hoist_y_new.get().strip()
        new_left_travel_x = self.left_travel_x_new.get().strip()
        new_left_hoist_y = self.left_hoist_y_new.get().strip()

        # Check if at least one value is provided
        if not (new_right_travel_x or new_right_hoist_y or new_left_travel_x or new_left_hoist_y):
            self.status_message.config(text="Please enter at least one new value", foreground="red")
            return

        try:
            stacker_data = self.mapping_data[self.current_stacker]

            if config["double_mapping"]:
                idx = self.selected_mapping_index.get() - 1
                current_data = stacker_data[floor][channel][idx]
            else:
                current_data = stacker_data[floor][channel]

            # Handle synchronization between LEFT and RIGHT sides for Travel_X
            if new_right_travel_x and self.sync_lr.get():
                new_left_travel_x = new_right_travel_x
                self.left_travel_x_new.delete(0, tk.END)
                self.left_travel_x_new.insert(0, new_right_travel_x)
            elif new_left_travel_x and self.sync_lr.get():
                new_right_travel_x = new_left_travel_x
                self.right_travel_x_new.delete(0, tk.END)
                self.right_travel_x_new.insert(0, new_left_travel_x)

            # Create updated mapping data
            updated_data = {
                "Right": {
                    "Travel_X": new_right_travel_x if new_right_travel_x else current_data["Right"]["Travel_X"],
                    "Hoist_Y": new_right_hoist_y if new_right_hoist_y else current_data["Right"]["Hoist_Y"]
                },
                "Left": {
                    "Travel_X": new_left_travel_x if new_left_travel_x else current_data["Left"]["Travel_X"],
                    "Hoist_Y": new_left_hoist_y if new_left_hoist_y else current_data["Left"]["Hoist_Y"]
                }
            }

            # Update the mapping data
            if config["double_mapping"]:
                stacker_data[floor][channel][idx] = updated_data
                status_text = f"Updated {self.current_stacker} Floor {floor}, Channel {channel}, Mapping {idx + 1}"
            else:
                stacker_data[floor][channel] = updated_data
                status_text = f"Updated {self.current_stacker} Floor {floor}, Channel {channel}"

            # Update displays
            self.update_current_values_display()
            self.populate_treeview()

            # Clear new value entries
            self.clear_new_value_entries()

            self.status_message.config(text=status_text, foreground="green")

        except (KeyError, IndexError) as e:
            self.status_message.config(text=f"Error updating mapping: {e}", foreground="red")

    # PLC Communication Methods (CORRECTED FROM SECOND PROGRAM)
    def disconnect_plc(self):
        """Disconnect from current PLC"""
        try:
            if self.plc:
                self.plc.disconnect()
        except:
            pass
        self.plc = None
        self.plc_connected = False
        self.connection_label.config(text="Not Connected", foreground="red")
        self.conn_status_label.config(text="PLC: Disconnected")
        self.connect_button.config(text="Connect to PLC")

    def connect_to_plc(self):
        """Connect to the Siemens PLC"""
        try:
            if not SNAP7_AVAILABLE:
                messagebox.showwarning("Module Missing",
                                       "The snap7 module is not installed. PLC connection is disabled.\n\n"
                                       "To enable PLC connection, please install python-snap7:\n"
                                       "pip install python-snap7")
                return

            if self.plc_connected:
                self.disconnect_plc()
                return

            ip = self.plc_ip.get()
            rack = self.plc_rack.get()
            slot = self.plc_slot.get()

            self.plc = snap7.client.Client()
            self.plc.connect(ip, rack, slot)

            if self.plc.get_connected():
                self.plc_connected = True
                self.connection_label.config(text=f"Connected to {self.current_stacker}", foreground="green")
                self.conn_status_label.config(text="PLC: Connected")
                self.connect_button.config(text="Disconnect from PLC")
                self.status_label.config(text=f"Connected to {self.current_stacker} PLC at {ip}")
                messagebox.showinfo("Connection", f"Successfully connected to {self.current_stacker} PLC at {ip}")
            else:
                messagebox.showerror("Connection Error", f"Failed to connect to {self.current_stacker} PLC at {ip}")
        except Exception as e:
            messagebox.showerror("Connection Error", f"Error connecting to {self.current_stacker} PLC: {e}")

    def calculate_plc_offset(self, floor, channel, mapping_idx=0):
        """
        Calculate PLC offset based on stacker configuration including floor

        CORRECTED FORMULA:
        The PLC memory is organized sequentially in this order:
        Floor 1: Channel 1, Channel 2, ..., Channel N
        Floor 2: Channel 1, Channel 2, ..., Channel N
        ...and so on

        For double mapping stackers:
        Each channel has 2 mappings, each taking 4 bytes

        For single mapping stackers:
        Each channel has 1 mapping, taking 4 bytes
        """
        config = self.get_current_config()

        if config["double_mapping"]:
            # For double mapping stackers (1A10, 1B10)
            # Each channel has 2 mappings, each mapping takes 4 bytes
            # Formula: ((floor-1) * channels * 2 + (channel-1) * 2 + mapping_idx) * 4
            offset = ((floor - 1) * config["channels"] * 2 + (channel - 1) * 2 + mapping_idx) * 4
            print(
                f"Double mapping offset for {self.current_stacker}: Floor={floor}, Channel={channel}, Mapping={mapping_idx + 1}")
            print(
                f"Calculation: ((floor-1={floor - 1}) * channels={config['channels']} * 2 + (channel-1={channel - 1}) * 2 + mapping_idx={mapping_idx}) * 4 = {offset}")
        else:
            # For single mapping stackers (1C10, 1D10, 1E10, 1F10)
            # Each channel has 1 mapping, each mapping takes 4 bytes
            # Formula: ((floor-1) * channels + (channel-1)) * 4
            offset = ((floor - 1) * config["channels"] + (channel - 1)) * 4
            print(f"Single mapping offset for {self.current_stacker}: Floor={floor}, Channel={channel}")
            print(
                f"Calculation: ((floor-1={floor - 1}) * channels={config['channels']} + (channel-1={channel - 1})) * 4 = {offset}")

        return offset

    def read_from_plc(self):
        """Read mapping data from PLC for current selection - CORRECTED VERSION with REAL support"""
        if not SNAP7_AVAILABLE:
            messagebox.showwarning("Module Missing",
                                   "The snap7 module is not installed. PLC connection is disabled.\n\n"
                                   "To enable PLC connection, please install python-snap7:\n"
                                   "pip install python-snap7")
            return

        if not self.plc_connected:
            messagebox.showwarning("Not Connected", "Please connect to the PLC first")
            return

        floor = self.selected_floor.get()
        channel = self.selected_channel.get()
        config = self.get_current_config()
        data_type = self.get_stacker_data_type(self.current_stacker)

        try:
            db_right_travel_x = int(self.db_right_travel_x.get())
            db_right_hoist_y = int(self.db_right_hoist_y.get())
            db_left_travel_x = int(self.db_left_travel_x.get())
            db_left_hoist_y = int(self.db_left_hoist_y.get())

            if config["double_mapping"]:
                mapping_idx = self.selected_mapping_index.get() - 1
                offset = self.calculate_plc_offset(floor, channel, mapping_idx)
                print(
                    f"Reading {self.current_stacker} Floor {floor}, Channel {channel}, Mapping {mapping_idx + 1} at offset {offset}")
            else:
                offset = self.calculate_plc_offset(floor, channel)
                print(f"Reading {self.current_stacker} Floor {floor}, Channel {channel} at offset {offset}")

            try:
                # Read all 4 values using the calculated offset
                right_travel_x_data = self.plc.db_read(db_right_travel_x, offset, 4)
                right_hoist_y_data = self.plc.db_read(db_right_hoist_y, offset, 4)
                left_travel_x_data = self.plc.db_read(db_left_travel_x, offset, 4)
                left_hoist_y_data = self.plc.db_read(db_left_hoist_y, offset, 4)

                # Convert based on data type
                if data_type == "INT":
                    right_travel_x_value = str(int.from_bytes(right_travel_x_data, byteorder='big', signed=True))
                    right_hoist_y_value = str(int.from_bytes(right_hoist_y_data, byteorder='big', signed=True))
                    left_travel_x_value = str(int.from_bytes(left_travel_x_data, byteorder='big', signed=True))
                    left_hoist_y_value = str(int.from_bytes(left_hoist_y_data, byteorder='big', signed=True))
                else:  # REAL
                    import struct
                    right_travel_x_value = f"{struct.unpack('>f', right_travel_x_data)[0]:.1f}"
                    right_hoist_y_value = f"{struct.unpack('>f', right_hoist_y_data)[0]:.1f}"
                    left_travel_x_value = f"{struct.unpack('>f', left_travel_x_data)[0]:.1f}"
                    left_hoist_y_value = f"{struct.unpack('>f', left_hoist_y_data)[0]:.1f}"

                print(
                    f"Read values from offset {offset} ({data_type}): R_Travel={right_travel_x_value}, R_Hoist={right_hoist_y_value}, L_Travel={left_travel_x_value}, L_Hoist={left_hoist_y_value}")

                # Update the mapping data structure
                stacker_data = self.mapping_data[self.current_stacker]

                if config["double_mapping"]:
                    idx = self.selected_mapping_index.get() - 1
                    stacker_data[floor][channel][idx]["Right"]["Travel_X"] = right_travel_x_value
                    stacker_data[floor][channel][idx]["Right"]["Hoist_Y"] = right_hoist_y_value
                    stacker_data[floor][channel][idx]["Left"]["Travel_X"] = left_travel_x_value
                    stacker_data[floor][channel][idx]["Left"]["Hoist_Y"] = left_hoist_y_value
                else:
                    stacker_data[floor][channel]["Right"]["Travel_X"] = right_travel_x_value
                    stacker_data[floor][channel]["Right"]["Hoist_Y"] = right_hoist_y_value
                    stacker_data[floor][channel]["Left"]["Travel_X"] = left_travel_x_value
                    stacker_data[floor][channel]["Left"]["Hoist_Y"] = left_hoist_y_value

                # Update the display
                self.update_current_values_display()
                self.populate_treeview()

                self.status_message.config(
                    text=f"Successfully read {data_type} values from PLC for {self.current_stacker} Floor {floor} Channel {channel} (Offset: {offset})",
                    foreground="green"
                )
                self.status_label.config(text=f"Read data for Floor {floor}, Channel {channel}")

            except Exception as e:
                print(f"Error details: {type(e).__name__}: {e}")
                import traceback
                traceback.print_exc()
                raise Exception(f"Error reading {data_type} values from PLC DBs at offset {offset}: {e}")
        except Exception as e:
            messagebox.showerror("Read Error", f"Error reading from PLC: {e}")

    def write_all_to_plc(self):
        """Write all mapping data to PLC for current stacker - NEW FUNCTION"""
        if not SNAP7_AVAILABLE:
            messagebox.showwarning("Module Missing",
                                   "The snap7 module is not installed. PLC connection is disabled.\n\n"
                                   "To enable PLC connection, please install python-snap7:\n"
                                   "pip install python-snap7")
            return

        if not self.plc_connected:
            messagebox.showwarning("Not Connected", "Please connect to the PLC first")
            return

        config = self.get_current_config()
        data_type = self.get_stacker_data_type(self.current_stacker)

        try:
            db_right_travel_x = int(self.db_right_travel_x.get())
            db_right_hoist_y = int(self.db_right_hoist_y.get())
            db_left_travel_x = int(self.db_left_travel_x.get())
            db_left_hoist_y = int(self.db_left_hoist_y.get())

            # Create progress dialog
            progress_window = tk.Toplevel(self.root)
            progress_window.title(f"Writing to PLC - {self.current_stacker}")
            progress_window.geometry("400x120")
            progress_window.transient(self.root)
            progress_window.grab_set()

            progress_label = ttk.Label(progress_window,
                                       text=f"Writing {self.current_stacker} {data_type} values to PLC...")
            progress_label.pack(pady=10)

            progress_bar = ttk.Progressbar(progress_window, mode="determinate", length=350)
            progress_bar.pack(pady=10)

            # Calculate total operations based on configuration
            if config["double_mapping"]:
                total_operations = config["floors"] * config["channels"] * 2
            else:
                total_operations = config["floors"] * config["channels"]

            current_operation = 0
            progress_bar["maximum"] = total_operations

            error_count = 0
            success_count = 0
            stacker_data = self.mapping_data[self.current_stacker]

            print(f"Starting to write all {data_type} data for {self.current_stacker}")
            print(
                f"Configuration: {config['floors']} floors, {config['channels']} channels, Double mapping: {config['double_mapping']}")

            for floor in range(1, config["floors"] + 1):
                for channel in range(1, config["channels"] + 1):
                    if config["double_mapping"]:
                        # Write both mappings for double mapping stackers (1A10, 1B10)
                        for mapping_idx in [0, 1]:
                            current_operation += 1
                            progress_bar["value"] = current_operation
                            progress_label.config(
                                text=f"Writing {self.current_stacker} Floor {floor}, Channel {channel}, Mapping {mapping_idx + 1}...")
                            progress_window.update()

                            offset = self.calculate_plc_offset(floor, channel, mapping_idx)
                            print(f"Writing F{floor}C{channel}M{mapping_idx + 1} at offset {offset}")

                            try:
                                # Get values for this mapping
                                mapping_data = stacker_data[floor][channel][mapping_idx]
                                right_travel_x_value = self.format_value_for_stacker(mapping_data["Right"]["Travel_X"],
                                                                                     self.current_stacker)
                                right_hoist_y_value = self.format_value_for_stacker(mapping_data["Right"]["Hoist_Y"],
                                                                                    self.current_stacker)
                                left_travel_x_value = self.format_value_for_stacker(mapping_data["Left"]["Travel_X"],
                                                                                    self.current_stacker)
                                left_hoist_y_value = self.format_value_for_stacker(mapping_data["Left"]["Hoist_Y"],
                                                                                   self.current_stacker)

                                if data_type == "INT":
                                    # Write INTEGER values
                                    self.plc.db_write(db_right_travel_x, offset, bytearray([int(right_travel_x_value)]))
                                    self.plc.db_write(db_right_hoist_y, offset, bytearray([int(right_hoist_y_value)]))
                                    self.plc.db_write(db_left_travel_x, offset, bytearray([int(left_travel_x_value)]))
                                    self.plc.db_write(db_left_hoist_y, offset, bytearray([int(left_hoist_y_value)]))
                                else:  # REAL
                                    import struct
                                    # Write REAL values
                                    self.plc.db_write(db_right_travel_x, offset,
                                                      bytearray(struct.pack('>f', float(right_travel_x_value))))
                                    self.plc.db_write(db_right_hoist_y, offset,
                                                      bytearray(struct.pack('>f', float(right_hoist_y_value))))
                                    self.plc.db_write(db_left_travel_x, offset,
                                                      bytearray(struct.pack('>f', float(left_travel_x_value))))
                                    self.plc.db_write(db_left_hoist_y, offset,
                                                      bytearray(struct.pack('>f', float(left_hoist_y_value))))

                                success_count += 1
                                print(
                                    f"✓ Wrote {self.current_stacker} F{floor}C{channel}M{mapping_idx + 1} (offset {offset}, {data_type}): R({right_travel_x_value},{right_hoist_y_value}) L({left_travel_x_value},{left_hoist_y_value})")

                            except Exception as e:
                                error_count += 1
                                print(
                                    f"✗ Error writing {self.current_stacker} Floor {floor}, Channel {channel}, Mapping {mapping_idx + 1} at offset {offset}: {e}")
                    else:
                        # Write single mapping for single mapping stackers (1C10, 1D10, 1E10, 1F10)
                        current_operation += 1
                        progress_bar["value"] = current_operation
                        progress_label.config(
                            text=f"Writing {self.current_stacker} Floor {floor}, Channel {channel}...")
                        progress_window.update()

                        offset = self.calculate_plc_offset(floor, channel)
                        print(f"Writing F{floor}C{channel} at offset {offset}")

                        try:
                            # Get values for this mapping
                            mapping_data = stacker_data[floor][channel]
                            right_travel_x_value = self.format_value_for_stacker(mapping_data["Right"]["Travel_X"],
                                                                                 self.current_stacker)
                            right_hoist_y_value = self.format_value_for_stacker(mapping_data["Right"]["Hoist_Y"],
                                                                                self.current_stacker)
                            left_travel_x_value = self.format_value_for_stacker(mapping_data["Left"]["Travel_X"],
                                                                                self.current_stacker)
                            left_hoist_y_value = self.format_value_for_stacker(mapping_data["Left"]["Hoist_Y"],
                                                                               self.current_stacker)

                            if data_type == "INT":
                                # Write INTEGER values
                                self.plc.db_write(db_right_travel_x, offset, bytearray([int(right_travel_x_value)]))
                                self.plc.db_write(db_right_hoist_y, offset, bytearray([int(right_hoist_y_value)]))
                                self.plc.db_write(db_left_travel_x, offset, bytearray([int(left_travel_x_value)]))
                                self.plc.db_write(db_left_hoist_y, offset, bytearray([int(left_hoist_y_value)]))
                            else:  # REAL
                                import struct
                                # Write REAL values
                                self.plc.db_write(db_right_travel_x, offset,
                                                  bytearray(struct.pack('>f', float(right_travel_x_value))))
                                self.plc.db_write(db_right_hoist_y, offset,
                                                  bytearray(struct.pack('>f', float(right_hoist_y_value))))
                                self.plc.db_write(db_left_travel_x, offset,
                                                  bytearray(struct.pack('>f', float(left_travel_x_value))))
                                self.plc.db_write(db_left_hoist_y, offset,
                                                  bytearray(struct.pack('>f', float(left_hoist_y_value))))

                            success_count += 1
                            print(
                                f"✓ Wrote {self.current_stacker} F{floor}C{channel} (offset {offset}, {data_type}): R({right_travel_x_value},{right_hoist_y_value}) L({left_travel_x_value},{left_hoist_y_value})")

                        except Exception as e:
                            error_count += 1
                            print(
                                f"✗ Error writing {self.current_stacker} Floor {floor}, Channel {channel} at offset {offset}: {e}")

                            # Close progress dialog
            progress_window.destroy()

            # Show summary message
            total_expected = total_operations
            summary_message = (f"Write Complete for {self.current_stacker} ({data_type} values)\n\n"
                               f"📊 Results:\n"
                               f"• Total expected: {total_expected}\n"
                               f"• Successfully written: {success_count}\n"
                               f"• Errors: {error_count}\n"
                               f"• Success rate: {(success_count / total_expected * 100):.1f}%\n\n"
                               f"Configuration:\n"
                               f"• Floors: {config['floors']}\n"
                               f"• Channels: {config['channels']}\n"
                               f"• Data type: {data_type}\n"
                               f"• Mapping type: {'Double' if config['double_mapping'] else 'Single'}")

            if error_count > 0:
                messagebox.showwarning("Write Complete with Errors",
                                       summary_message + f"\n\n⚠️ Check console for error details.")
            else:
                messagebox.showinfo("Write Complete",
                                    summary_message + f"\n\n✅ All {data_type} data written successfully!")

            self.status_label.config(
                text=f"Wrote all {data_type} data to PLC for stacker {self.current_stacker} ({success_count}/{total_expected})")

        except Exception as e:
            try:
                progress_window.destroy()
            except:
                pass
            messagebox.showerror("Write Error", f"Error writing all values to PLC: {e}")
            print(f"Critical error in write_all_to_plc: {e}")
            import traceback
            traceback.print_exc()
    def write_to_plc(self):
        """Write mapping data to PLC for current selection - CORRECTED VERSION with REAL support"""
        if not SNAP7_AVAILABLE:
            messagebox.showwarning("Module Missing",
                                   "The snap7 module is not installed. PLC connection is disabled.\n\n"
                                   "To enable PLC connection, please install python-snap7:\n"
                                   "pip install python-snap7")
            return

        if not self.plc_connected:
            messagebox.showwarning("Not Connected", "Please connect to the PLC first")
            return

        floor = self.selected_floor.get()
        channel = self.selected_channel.get()
        config = self.get_current_config()
        data_type = self.get_stacker_data_type(self.current_stacker)

        try:
            db_right_travel_x = int(self.db_right_travel_x.get())
            db_right_hoist_y = int(self.db_right_hoist_y.get())
            db_left_travel_x = int(self.db_left_travel_x.get())
            db_left_hoist_y = int(self.db_left_hoist_y.get())

            if config["double_mapping"]:
                mapping_idx = self.selected_mapping_index.get() - 1
                offset = self.calculate_plc_offset(floor, channel, mapping_idx)
                print(f"Writing {self.current_stacker} Floor {floor}, Channel {channel}, Mapping {mapping_idx + 1}")
            else:
                offset = self.calculate_plc_offset(floor, channel)
                print(f"Writing {self.current_stacker} Floor {floor}, Channel {channel}")

            stacker_data = self.mapping_data[self.current_stacker]

            if config["double_mapping"]:
                idx = self.selected_mapping_index.get() - 1
                current_data = stacker_data[floor][channel][idx]
            else:
                current_data = stacker_data[floor][channel]

            # Get values and convert based on data type
            if data_type == "INT":
                right_travel_x_value = int(float(current_data["Right"]["Travel_X"]))
                right_hoist_y_value = int(float(current_data["Right"]["Hoist_Y"]))
                left_travel_x_value = int(float(current_data["Left"]["Travel_X"]))
                left_hoist_y_value = int(float(current_data["Left"]["Hoist_Y"]))
            else:  # REAL
                right_travel_x_value = float(current_data["Right"]["Travel_X"])
                right_hoist_y_value = float(current_data["Right"]["Hoist_Y"])
                left_travel_x_value = float(current_data["Left"]["Travel_X"])
                left_hoist_y_value = float(current_data["Left"]["Hoist_Y"])

            print(
                f"Writing {data_type} values: R_Travel={right_travel_x_value}, R_Hoist={right_hoist_y_value}, L_Travel={left_travel_x_value}, L_Hoist={left_hoist_y_value}")

            try:
                if data_type == "INT":
                    # Write INTEGER values
                    right_travel_x_buffer = bytearray(4)
                    value_bytes = right_travel_x_value.to_bytes(4, byteorder='big', signed=True)
                    for i in range(4):
                        right_travel_x_buffer[i] = value_bytes[i]
                    self.plc.db_write(db_right_travel_x, offset, right_travel_x_buffer)

                    right_hoist_y_buffer = bytearray(4)
                    value_bytes = right_hoist_y_value.to_bytes(4, byteorder='big', signed=True)
                    for i in range(4):
                        right_hoist_y_buffer[i] = value_bytes[i]
                    self.plc.db_write(db_right_hoist_y, offset, right_hoist_y_buffer)

                    left_travel_x_buffer = bytearray(4)
                    value_bytes = left_travel_x_value.to_bytes(4, byteorder='big', signed=True)
                    for i in range(4):
                        left_travel_x_buffer[i] = value_bytes[i]
                    self.plc.db_write(db_left_travel_x, offset, left_travel_x_buffer)

                    left_hoist_y_buffer = bytearray(4)
                    value_bytes = left_hoist_y_value.to_bytes(4, byteorder='big', signed=True)
                    for i in range(4):
                        left_hoist_y_buffer[i] = value_bytes[i]
                    self.plc.db_write(db_left_hoist_y, offset, left_hoist_y_buffer)

                else:  # REAL
                    import struct
                    # Write REAL values
                    right_travel_x_buffer = bytearray(struct.pack('>f', right_travel_x_value))
                    self.plc.db_write(db_right_travel_x, offset, right_travel_x_buffer)

                    right_hoist_y_buffer = bytearray(struct.pack('>f', right_hoist_y_value))
                    self.plc.db_write(db_right_hoist_y, offset, right_hoist_y_buffer)

                    left_travel_x_buffer = bytearray(struct.pack('>f', left_travel_x_value))
                    self.plc.db_write(db_left_travel_x, offset, left_travel_x_buffer)

                    left_hoist_y_buffer = bytearray(struct.pack('>f', left_hoist_y_value))
                    self.plc.db_write(db_left_hoist_y, offset, left_hoist_y_buffer)

                self.status_message.config(
                    text=f"Successfully wrote {data_type} values to PLC for {self.current_stacker} Floor {floor} Channel {channel}",
                    foreground="green"
                )
                self.status_label.config(text=f"Written data for Floor {floor}, Channel {channel}")
                messagebox.showinfo("Success", f"{data_type} data written to PLC for Floor {floor}, Channel {channel}")

            except Exception as e:
                print(f"Error details: {type(e).__name__}: {e}")
                import traceback
                traceback.print_exc()
                raise Exception(f"Error writing {data_type} values to PLC DBs: {e}")

        except Exception as e:
            messagebox.showerror("Write Error", f"Error writing to PLC: {e}")

    def read_all_from_plc(self):
        """Read all mapping data from PLC for current stacker - CORRECTED VERSION with REAL support"""
        if not SNAP7_AVAILABLE:
            messagebox.showwarning("Module Missing",
                                   "The snap7 module is not installed. PLC connection is disabled.\n\n"
                                   "To enable PLC connection, please install python-snap7:\n"
                                   "pip install python-snap7")
            return

        if not self.plc_connected:
            messagebox.showwarning("Not Connected", "Please connect to the PLC first")
            return

        try:
            db_right_travel_x = int(self.db_right_travel_x.get())
            db_right_hoist_y = int(self.db_right_hoist_y.get())
            db_left_travel_x = int(self.db_left_travel_x.get())
            db_left_hoist_y = int(self.db_left_hoist_y.get())

            config = self.get_current_config()
            data_type = self.get_stacker_data_type(self.current_stacker)

            # Create progress dialog
            progress_window = tk.Toplevel(self.root)
            progress_window.title(f"Reading from PLC - {self.current_stacker}")
            progress_window.geometry("400x120")
            progress_window.transient(self.root)
            progress_window.grab_set()

            progress_label = ttk.Label(progress_window,
                                       text=f"Reading {self.current_stacker} {data_type} values from PLC...")
            progress_label.pack(pady=10)

            progress_bar = ttk.Progressbar(progress_window, mode="determinate", length=350)
            progress_bar.pack(pady=10)

            # Calculate total operations based on configuration
            if config["double_mapping"]:
                total_operations = config["floors"] * config["channels"] * 2
            else:
                total_operations = config["floors"] * config["channels"]

            current_operation = 0
            progress_bar["maximum"] = total_operations

            error_count = 0
            success_count = 0
            stacker_data = self.mapping_data[self.current_stacker]

            print(f"Starting to read all {data_type} data for {self.current_stacker}")
            print(
                f"Configuration: {config['floors']} floors, {config['channels']} channels, Double mapping: {config['double_mapping']}")

            for floor in range(1, config["floors"] + 1):
                for channel in range(1, config["channels"] + 1):
                    if config["double_mapping"]:
                        # Read both mappings for double mapping stackers (1A10, 1B10)
                        for mapping_idx in [0, 1]:
                            current_operation += 1
                            progress_bar["value"] = current_operation
                            progress_label.config(
                                text=f"Reading {self.current_stacker} Floor {floor}, Channel {channel}, Mapping {mapping_idx + 1}...")
                            progress_window.update()

                            offset = self.calculate_plc_offset(floor, channel, mapping_idx)
                            print(f"Reading F{floor}C{channel}M{mapping_idx + 1} at offset {offset}")

                            try:
                                # Read all 4 values
                                right_travel_x_data = self.plc.db_read(db_right_travel_x, offset, 4)
                                right_hoist_y_data = self.plc.db_read(db_right_hoist_y, offset, 4)
                                left_travel_x_data = self.plc.db_read(db_left_travel_x, offset, 4)
                                left_hoist_y_data = self.plc.db_read(db_left_hoist_y, offset, 4)

                                # Convert based on data type
                                if data_type == "INT":
                                    right_travel_x_value = str(
                                        int.from_bytes(right_travel_x_data, byteorder='big', signed=True))
                                    right_hoist_y_value = str(
                                        int.from_bytes(right_hoist_y_data, byteorder='big', signed=True))
                                    left_travel_x_value = str(
                                        int.from_bytes(left_travel_x_data, byteorder='big', signed=True))
                                    left_hoist_y_value = str(
                                        int.from_bytes(left_hoist_y_data, byteorder='big', signed=True))
                                else:  # REAL
                                    import struct
                                    right_travel_x_value = f"{struct.unpack('>f', right_travel_x_data)[0]:.1f}"
                                    right_hoist_y_value = f"{struct.unpack('>f', right_hoist_y_data)[0]:.1f}"
                                    left_travel_x_value = f"{struct.unpack('>f', left_travel_x_data)[0]:.1f}"
                                    left_hoist_y_value = f"{struct.unpack('>f', left_hoist_y_data)[0]:.1f}"

                                # Update the mapping data structure
                                stacker_data[floor][channel][mapping_idx]["Right"]["Travel_X"] = right_travel_x_value
                                stacker_data[floor][channel][mapping_idx]["Right"]["Hoist_Y"] = right_hoist_y_value
                                stacker_data[floor][channel][mapping_idx]["Left"]["Travel_X"] = left_travel_x_value
                                stacker_data[floor][channel][mapping_idx]["Left"]["Hoist_Y"] = left_hoist_y_value

                                success_count += 1
                                print(
                                    f"✓ Read {self.current_stacker} F{floor}C{channel}M{mapping_idx + 1} (offset {offset}, {data_type}): R({right_travel_x_value},{right_hoist_y_value}) L({left_travel_x_value},{left_hoist_y_value})")

                            except Exception as e:
                                error_count += 1
                                print(
                                    f"✗ Error reading {self.current_stacker} Floor {floor}, Channel {channel}, Mapping {mapping_idx + 1} at offset {offset}: {e}")
                    else:
                        # Read single mapping for single mapping stackers (1C10, 1D10, 1E10, 1F10)
                        current_operation += 1
                        progress_bar["value"] = current_operation
                        progress_label.config(
                            text=f"Reading {self.current_stacker} Floor {floor}, Channel {channel}...")
                        progress_window.update()

                        offset = self.calculate_plc_offset(floor, channel)
                        print(f"Reading F{floor}C{channel} at offset {offset}")

                        try:
                            # Read all 4 values
                            right_travel_x_data = self.plc.db_read(db_right_travel_x, offset, 4)
                            right_hoist_y_data = self.plc.db_read(db_right_hoist_y, offset, 4)
                            left_travel_x_data = self.plc.db_read(db_left_travel_x, offset, 4)
                            left_hoist_y_data = self.plc.db_read(db_left_hoist_y, offset, 4)

                            # Convert based on data type
                            if data_type == "INT":
                                right_travel_x_value = str(
                                    int.from_bytes(right_travel_x_data, byteorder='big', signed=True))
                                right_hoist_y_value = str(
                                    int.from_bytes(right_hoist_y_data, byteorder='big', signed=True))
                                left_travel_x_value = str(
                                    int.from_bytes(left_travel_x_data, byteorder='big', signed=True))
                                left_hoist_y_value = str(
                                    int.from_bytes(left_hoist_y_data, byteorder='big', signed=True))
                            else:  # REAL
                                import struct
                                right_travel_x_value = f"{struct.unpack('>f', right_travel_x_data)[0]:.1f}"
                                right_hoist_y_value = f"{struct.unpack('>f', right_hoist_y_data)[0]:.1f}"
                                left_travel_x_value = f"{struct.unpack('>f', left_travel_x_data)[0]:.1f}"
                                left_hoist_y_value = f"{struct.unpack('>f', left_hoist_y_data)[0]:.1f}"

                            # Update the mapping data structure
                            stacker_data[floor][channel]["Right"]["Travel_X"] = right_travel_x_value
                            stacker_data[floor][channel]["Right"]["Hoist_Y"] = right_hoist_y_value
                            stacker_data[floor][channel]["Left"]["Travel_X"] = left_travel_x_value
                            stacker_data[floor][channel]["Left"]["Hoist_Y"] = left_hoist_y_value

                            success_count += 1
                            print(
                                f"✓ Read {self.current_stacker} F{floor}C{channel} (offset {offset}, {data_type}): R({right_travel_x_value},{right_hoist_y_value}) L({left_travel_x_value},{left_hoist_y_value})")

                        except Exception as e:
                            error_count += 1
                            print(
                                f"✗ Error reading {self.current_stacker} Floor {floor}, Channel {channel} at offset {offset}: {e}")

            # Close progress dialog
            progress_window.destroy()

            # Update the UI display
            self.populate_treeview()
            self.update_current_values_display()

            # Show summary message
            total_expected = total_operations
            summary_message = (f"Read Complete for {self.current_stacker} ({data_type} values)\n\n"
                               f"📊 Results:\n"
                               f"• Total expected: {total_expected}\n"
                               f"• Successfully read: {success_count}\n"
                               f"• Errors: {error_count}\n"
                               f"• Success rate: {(success_count / total_expected * 100):.1f}%\n\n"
                               f"Configuration:\n"
                               f"• Floors: {config['floors']}\n"
                               f"• Channels: {config['channels']}\n"
                               f"• Data type: {data_type}\n"
                               f"• Mapping type: {'Double' if config['double_mapping'] else 'Single'}")

            if error_count > 0:
                messagebox.showwarning("Read Complete with Errors",
                                       summary_message + f"\n\n⚠️ Check console for error details.")
            else:
                messagebox.showinfo("Read Complete", summary_message + f"\n\n✅ All {data_type} data read successfully!")

            self.status_label.config(
                text=f"Read all {data_type} data from PLC for stacker {self.current_stacker} ({success_count}/{total_expected})")

        except Exception as e:
            try:
                progress_window.destroy()
            except:
                pass
            messagebox.showerror("Read Error", f"Error reading all values from PLC: {e}")
            print(f"Critical error in read_all_from_plc: {e}")
            import traceback
            traceback.print_exc()

    def initialize_mapping_data(self):
        """Initialize the data structure for all stackers - CORRECTED VERSION with proper data types"""
        data = {}

        for stacker_id, config in self.STACKER_CONFIGS.items():
            data[stacker_id] = {}
            data_type = self.get_stacker_data_type(stacker_id)

            for floor in range(1, config["floors"] + 1):
                data[stacker_id][floor] = {}

                for channel in range(1, config["channels"] + 1):
                    # Create sample data based on data type
                    if data_type == "INT":
                        sample_right_travel = str(1000 + floor * 100 + channel)
                        sample_right_hoist = str(2000 + floor * 100 + channel)
                        sample_left_travel = str(1100 + floor * 100 + channel)
                        sample_left_hoist = str(2100 + floor * 100 + channel)
                    else:  # REAL
                        sample_right_travel = f"{(1000 + floor * 100 + channel) + 0.5:.1f}"
                        sample_right_hoist = f"{(2000 + floor * 100 + channel) + 0.5:.1f}"
                        sample_left_travel = f"{(1100 + floor * 100 + channel) + 0.5:.1f}"
                        sample_left_hoist = f"{(2100 + floor * 100 + channel) + 0.5:.1f}"

                    if config["double_mapping"]:
                        # Double mapping for 1A10 and 1B10 (always INT)
                        data[stacker_id][floor][channel] = {
                            0: {  # First mapping
                                "Left": {"Travel_X": sample_left_travel, "Hoist_Y": sample_left_hoist},
                                "Right": {"Travel_X": sample_right_travel, "Hoist_Y": sample_right_hoist}
                            },
                            1: {  # Second mapping
                                "Left": {"Travel_X": str(int(float(
                                    sample_left_travel)) + 50) if data_type == "INT" else f"{float(sample_left_travel) + 50:.1f}",
                                         "Hoist_Y": str(int(float(
                                             sample_left_hoist)) + 50) if data_type == "INT" else f"{float(sample_left_hoist) + 50:.1f}"},
                                "Right": {"Travel_X": str(int(float(
                                    sample_right_travel)) + 50) if data_type == "INT" else f"{float(sample_right_travel) + 50:.1f}",
                                          "Hoist_Y": str(int(float(
                                              sample_right_hoist)) + 50) if data_type == "INT" else f"{float(sample_right_hoist) + 50:.1f}"}
                            }
                        }
                    else:
                        # Single mapping for 1C10, 1D10, 1E10, 1F10 (REAL)
                        data[stacker_id][floor][channel] = {
                            "Left": {"Travel_X": sample_left_travel, "Hoist_Y": sample_left_hoist},
                            "Right": {"Travel_X": sample_right_travel, "Hoist_Y": sample_right_hoist}
                        }

        print(f"Initialized mapping data with sample values:")
        print(f"• Double mapping stackers (1A10, 1B10): INT values")
        print(f"• Single mapping stackers (1C10, 1D10, 1E10, 1F10): REAL values")
        return data

    # File Operations (CORRECTED FROM SECOND PROGRAM)
    def export_to_excel(self):
        """Export all mapping data to Excel file with separate sheets for each stacker"""
        if not self.permissions.get("can_export_excel", False):
            messagebox.showerror("Access Denied", "You don't have permission to export Excel files")
            return

        if not EXCEL_AVAILABLE:
            messagebox.showerror("Error", "openpyxl library not available. Cannot export to Excel.")
            return

        try:
            from datetime import datetime

            # Ask user where to save the file
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            default_filename = f"ASRS_Mapping_Export_{timestamp}.xlsx"

            filepath = filedialog.asksaveasfilename(
                title="Save Excel file",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
                initialfile=default_filename
            )

            if not filepath:
                return

            # Create progress dialog
            progress_window = tk.Toplevel(self.root)
            progress_window.title("Exporting to Excel")
            progress_window.geometry("350x120")
            progress_window.transient(self.root)
            progress_window.grab_set()

            progress_label = ttk.Label(progress_window, text="Creating Excel file...")
            progress_label.pack(pady=10)

            progress_bar = ttk.Progressbar(progress_window, mode="determinate", length=300)
            progress_bar.pack(pady=10)
            progress_bar["maximum"] = 7
            progress_bar["value"] = 0
            progress_window.update()

            try:
                # Create workbook
                wb = Workbook()

                if 'Sheet' in wb.sheetnames:
                    wb.remove(wb['Sheet'])

                # Define styles
                header_font = Font(bold=True, color="FFFFFF")
                header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                center_alignment = Alignment(horizontal="center", vertical="center")

                # Create summary sheet
                progress_label.config(text="Creating summary sheet...")
                progress_window.update()

                summary_ws = wb.create_sheet("Summary", 0)

                # Add summary headers
                headers = ["Stacker", "PLC_IP", "Floors", "Channels", "Mapping_Type", "Total_Mappings"]
                for col_idx, header in enumerate(headers, 1):
                    cell = summary_ws.cell(row=1, column=col_idx)
                    cell.value = header
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = center_alignment

                # Add summary data
                row_idx = 2
                for stacker_id, config in self.STACKER_CONFIGS.items():
                    mapping_type = "Double Mapping" if config["double_mapping"] else "Single Mapping"
                    total_mappings = config["floors"] * config["channels"]
                    if config["double_mapping"]:
                        total_mappings *= 2

                    data_row = [
                        stacker_id,
                        config["plc_ip"],
                        config["floors"],
                        config["channels"],
                        mapping_type,
                        total_mappings
                    ]

                    for col_idx, value in enumerate(data_row, 1):
                        cell = summary_ws.cell(row=row_idx, column=col_idx)
                        cell.value = value
                        cell.alignment = center_alignment

                    row_idx += 1

                # Auto-adjust summary sheet column widths
                for column in summary_ws.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        if cell.value:
                            max_length = max(max_length, len(str(cell.value)))
                    adjusted_width = min(max_length + 3, 25)
                    if adjusted_width < 12:
                        adjusted_width = 12
                    summary_ws.column_dimensions[column_letter].width = adjusted_width

                progress_bar["value"] = 1
                progress_window.update()

                # Export each stacker
                stacker_count = 1
                for stacker_id, config in self.STACKER_CONFIGS.items():
                    progress_label.config(text=f"Exporting {stacker_id} data...")
                    progress_window.update()

                    ws = wb.create_sheet(stacker_id)

                    # Define headers based on mapping type
                    if config["double_mapping"]:
                        data_headers = ["Floor", "Channel", "Mapping", "RIGHT_Travel_X", "RIGHT_Hoist_Y",
                                        "LEFT_Travel_X", "LEFT_Hoist_Y"]
                    else:
                        data_headers = ["Floor", "Channel", "RIGHT_Travel_X", "RIGHT_Hoist_Y", "LEFT_Travel_X",
                                        "LEFT_Hoist_Y"]

                    # Add headers with styling
                    for col_idx, header in enumerate(data_headers, 1):
                        cell = ws.cell(row=1, column=col_idx)
                        cell.value = header
                        cell.font = header_font
                        cell.fill = header_fill
                        cell.alignment = center_alignment

                    # Add data rows
                    stacker_data = self.mapping_data[stacker_id]
                    row_idx = 2

                    for floor in range(1, config["floors"] + 1):
                        for channel in range(1, config["channels"] + 1):
                            if config["double_mapping"]:
                                for mapping_idx in [0, 1]:
                                    mapping_data = stacker_data[floor][channel][mapping_idx]

                                    data_row = [
                                        floor,
                                        channel,
                                        mapping_idx + 1,
                                        mapping_data["Right"]["Travel_X"],
                                        mapping_data["Right"]["Hoist_Y"],
                                        mapping_data["Left"]["Travel_X"],
                                        mapping_data["Left"]["Hoist_Y"]
                                    ]

                                    for col_idx, value in enumerate(data_row, 1):
                                        cell = ws.cell(row=row_idx, column=col_idx)
                                        cell.value = value
                                        cell.alignment = center_alignment

                                    row_idx += 1
                            else:
                                mapping_data = stacker_data[floor][channel]

                                data_row = [
                                    floor,
                                    channel,
                                    mapping_data["Right"]["Travel_X"],
                                    mapping_data["Right"]["Hoist_Y"],
                                    mapping_data["Left"]["Travel_X"],
                                    mapping_data["Left"]["Hoist_Y"]
                                ]

                                for col_idx, value in enumerate(data_row, 1):
                                    cell = ws.cell(row=row_idx, column=col_idx)
                                    cell.value = value
                                    cell.alignment = center_alignment

                                row_idx += 1

                    # Auto-adjust column widths
                    for column in ws.columns:
                        max_length = 0
                        column_letter = column[0].column_letter
                        for cell in column:
                            if cell.value:
                                max_length = max(max_length, len(str(cell.value)))
                        adjusted_width = min(max_length + 2, 20)
                        if adjusted_width < 10:
                            adjusted_width = 10
                        ws.column_dimensions[column_letter].width = adjusted_width

                    progress_bar["value"] = stacker_count + 1
                    progress_window.update()
                    stacker_count += 1

                # Save the workbook
                progress_label.config(text="Saving Excel file...")
                progress_window.update()

                wb.save(filepath)
                wb.close()

                progress_window.destroy()

                # Count total records
                total_records = 0
                for config in self.STACKER_CONFIGS.values():
                    records = config["floors"] * config["channels"]
                    if config["double_mapping"]:
                        records *= 2
                    total_records += records

                messagebox.showinfo("Export Successful",
                                    f"✅ Excel export completed successfully!\n\n"
                                    f"📁 File saved to:\n{filepath}\n\n"
                                    f"📊 Export summary:\n"
                                    f"• Summary sheet with stacker overview\n"
                                    f"• 6 individual stacker sheets\n"
                                    f"• {total_records:,} total mapping records\n"
                                    f"• Professional formatting with headers\n"
                                    f"• Auto-sized columns for readability")

                self.status_label.config(text=f"Data exported to {filepath}")

            except PermissionError:
                progress_window.destroy()
                messagebox.showerror("Permission Error",
                                     "Cannot save to the selected file.\n\n"
                                     "Please ensure:\n"
                                     "• The file is not open in Excel\n"
                                     "• You have write permissions to the folder\n"
                                     "• The file is not read-only")
            except Exception as e:
                progress_window.destroy()
                raise e

        except Exception as e:
            try:
                progress_window.destroy()
            except:
                pass
            messagebox.showerror("Export Error",
                                 f"❌ Error exporting to Excel:\n{str(e)}\n\n"
                                 f"💡 Troubleshooting:\n"
                                 f"• Install openpyxl: pip install openpyxl\n"
                                 f"• Close Excel if the file is open\n"
                                 f"• Check folder write permissions\n"
                                 f"• Try a different save location")

    def import_from_excel(self):
        """Import mapping data from Excel file"""
        if not self.permissions.get("can_import_excel", False):
            messagebox.showerror("Access Denied", "You don't have permission to import Excel files")
            return

        if not EXCEL_AVAILABLE:
            messagebox.showerror("Error", "openpyxl library not available. Cannot import from Excel.")
            return

        try:
            # Select Excel file
            filepath = filedialog.askopenfilename(
                title="Select Excel file to import",
                filetypes=[("Excel files", "*.xlsx"), ("Excel files", "*.xls"), ("All files", "*.*")]
            )

            if not filepath:
                return

            # Create progress dialog
            progress_window = tk.Toplevel(self.root)
            progress_window.title("Importing from Excel")
            progress_window.geometry("400x120")
            progress_window.transient(self.root)
            progress_window.grab_set()

            progress_label = ttk.Label(progress_window, text="Reading Excel file...")
            progress_label.pack(pady=10)

            progress_bar = ttk.Progressbar(progress_window, mode="determinate", length=350)
            progress_bar.pack(pady=10)
            progress_window.update()

            try:
                # Load workbook
                wb = openpyxl.load_workbook(filepath)

                # Get all sheet names (excluding Summary sheet)
                sheet_names = [name for name in wb.sheetnames if name != "Summary"]

                # Filter to only valid stacker names
                valid_stackers = [name for name in sheet_names if name in self.STACKER_CONFIGS.keys()]

                if not valid_stackers:
                    progress_window.destroy()
                    messagebox.showerror("Import Error",
                                         f"No valid stacker sheets found in Excel file.\n\n"
                                         f"Expected sheets: {list(self.STACKER_CONFIGS.keys())}\n"
                                         f"Found sheets: {sheet_names}")
                    return

                progress_bar["maximum"] = len(valid_stackers)
                imported_count = 0
                error_count = 0

                # Process each stacker sheet
                for idx, stacker_id in enumerate(valid_stackers):
                    progress_label.config(text=f"Importing {stacker_id} data...")
                    progress_bar["value"] = idx
                    progress_window.update()

                    try:
                        ws = wb[stacker_id]
                        config = self.STACKER_CONFIGS[stacker_id]

                        # Read all rows (skip header row)
                        rows = list(ws.iter_rows(min_row=2, values_only=True))

                        for row in rows:
                            if not row or not any(row):  # Skip empty rows
                                continue

                            try:
                                if config["double_mapping"]:
                                    # Expected format: Floor, Channel, Mapping, RIGHT_Travel_X, RIGHT_Hoist_Y, LEFT_Travel_X, LEFT_Hoist_Y
                                    if len(row) < 7:
                                        continue

                                    floor = int(row[0])
                                    channel = int(row[1])
                                    mapping_num = int(row[2])
                                    right_travel_x = str(row[3]) if row[3] is not None else "0"
                                    right_hoist_y = str(row[4]) if row[4] is not None else "0"
                                    left_travel_x = str(row[5]) if row[5] is not None else "0"
                                    left_hoist_y = str(row[6]) if row[6] is not None else "0"

                                    # Validate ranges
                                    if (1 <= floor <= config["floors"] and
                                            1 <= channel <= config["channels"] and
                                            mapping_num in [1, 2]):
                                        mapping_idx = mapping_num - 1

                                        # Update the mapping data
                                        self.mapping_data[stacker_id][floor][channel][mapping_idx] = {
                                            "Right": {"Travel_X": right_travel_x, "Hoist_Y": right_hoist_y},
                                            "Left": {"Travel_X": left_travel_x, "Hoist_Y": left_hoist_y}
                                        }
                                        imported_count += 1

                                else:
                                    # Expected format: Floor, Channel, RIGHT_Travel_X, RIGHT_Hoist_Y, LEFT_Travel_X, LEFT_Hoist_Y
                                    if len(row) < 6:
                                        continue

                                    floor = int(row[0])
                                    channel = int(row[1])
                                    right_travel_x = str(row[2]) if row[2] is not None else "0"
                                    right_hoist_y = str(row[3]) if row[3] is not None else "0"
                                    left_travel_x = str(row[4]) if row[4] is not None else "0"
                                    left_hoist_y = str(row[5]) if row[5] is not None else "0"

                                    # Validate ranges
                                    if (1 <= floor <= config["floors"] and
                                            1 <= channel <= config["channels"]):
                                        # Update the mapping data
                                        self.mapping_data[stacker_id][floor][channel] = {
                                            "Right": {"Travel_X": right_travel_x, "Hoist_Y": right_hoist_y},
                                            "Left": {"Travel_X": left_travel_x, "Hoist_Y": left_hoist_y}
                                        }
                                        imported_count += 1

                            except (ValueError, IndexError, KeyError) as e:
                                error_count += 1
                                print(f"Error processing row in {stacker_id}: {row} - {e}")
                                continue

                    except Exception as e:
                        error_count += 1
                        print(f"Error processing sheet {stacker_id}: {e}")
                        continue

                wb.close()
                progress_window.destroy()

                # Update the UI
                self.populate_treeview()
                self.update_current_values_display()

                # Show results
                if error_count > 0:
                    messagebox.showinfo("Import Complete",
                                        f"✅ Import completed!\n\n"
                                        f"📊 Results:\n"
                                        f"• Successfully imported: {imported_count} records\n"
                                        f"• Errors encountered: {error_count} records\n"
                                        f"• Processed stackers: {', '.join(valid_stackers)}\n\n"
                                        f"⚠️ Check console for error details.")
                else:
                    messagebox.showinfo("Import Successful",
                                        f"✅ Excel import completed successfully!\n\n"
                                        f"📊 Results:\n"
                                        f"• Successfully imported: {imported_count} records\n"
                                        f"• Processed stackers: {', '.join(valid_stackers)}\n\n"
                                        f"💡 Don't forget to save your changes!")

                self.status_label.config(text=f"Imported {imported_count} records from Excel")

            except PermissionError:
                progress_window.destroy()
                messagebox.showerror("Permission Error",
                                     "Cannot read the selected Excel file.\n\n"
                                     "Please ensure:\n"
                                     "• The file is not open in Excel\n"
                                     "• You have read permissions for the file")

            except Exception as e:
                progress_window.destroy()
                raise e

        except Exception as e:
            try:
                progress_window.destroy()
            except:
                pass
            messagebox.showerror("Import Error",
                                 f"❌ Error importing from Excel:\n{str(e)}\n\n"
                                 f"💡 Troubleshooting:\n"
                                 f"• Ensure Excel file was exported from this program\n"
                                 f"• Check that sheet names match stacker IDs\n"
                                 f"• Verify data format matches export format\n"
                                 f"• Close Excel if the file is open")

    def save_mapping_data(self):
        """Save mapping data to a JSON file"""
        if not self.permissions.get("can_save_data", False):
            messagebox.showerror("Access Denied", "You don't have permission to save data")
            return

        try:
            filename = "asrs_mapping_multi_stacker.json"

            with open(filename, 'w') as f:
                json.dump(self.mapping_data, f, indent=4, sort_keys=True)

            self.status_label.config(text=f"Data saved to {filename}")
            messagebox.showinfo("Save Success", f"Mapping data saved to {filename}")
        except Exception as e:
            messagebox.showerror("Save Error", f"Failed to save data:\n{str(e)}")

    def load_mapping_data(self):
        """Load mapping data from a JSON file if available"""
        try:
            filename = "asrs_mapping_multi_stacker.json"

            if os.path.exists(filename):
                with open(filename, 'r') as f:
                    loaded_data = json.load(f)

                # Validate and update the mapping data
                for stacker_id in self.STACKER_CONFIGS.keys():
                    if stacker_id in loaded_data:
                        config = self.STACKER_CONFIGS[stacker_id]

                        for floor in range(1, config["floors"] + 1):
                            if str(floor) in loaded_data[stacker_id]:
                                for channel in range(1, config["channels"] + 1):
                                    if str(channel) in loaded_data[stacker_id][str(floor)]:
                                        entry = loaded_data[stacker_id][str(floor)][str(channel)]

                                        if config["double_mapping"]:
                                            if isinstance(entry, dict):
                                                for idx in [0, 1]:
                                                    if str(idx) in entry:
                                                        mapping_entry = entry[str(idx)]
                                                        if "Right" in mapping_entry and "Left" in mapping_entry:
                                                            self.mapping_data[stacker_id][floor][channel][
                                                                idx] = mapping_entry
                                        else:
                                            if isinstance(entry, dict) and "Right" in entry and "Left" in entry:
                                                self.mapping_data[stacker_id][floor][channel] = entry

                # Update the UI
                self.populate_treeview()
                self.update_current_values_display()
                self.status_label.config(text=f"Data loaded from {filename}")
                print(f"Mapping data loaded from {filename}")
            else:
                print(f"No saved data file found ({filename})")
        except Exception as e:
            print(f"Error loading mapping data: {e}")
            messagebox.showerror("Load Error", f"Failed to load data:\n{str(e)}")

    # Utility Methods
    def logout(self):
        """Handle logout"""
        if messagebox.askyesno("Logout", f"Logout {self.username} and return to login screen?"):
            if self.plc_connected:
                self.disconnect_plc()

            self.root.destroy()
            main()

    def on_closing(self):
        """Handle application closing"""
        if messagebox.askokcancel("Quit", "Do you want to quit the application?"):
            if self.plc_connected:
                self.disconnect_plc()

            self.root.destroy()

    def show_about(self):
        """Show about dialog"""
        about_text = """ASRS Mapping System v1.0

Automated Storage & Retrieval System
Position Mapping Configuration Tool

Features:
• Multi-stacker support (1A10-1F10)
• Double mapping for stackers 1A10 & 1B10:
  - Each channel has 2 mappings
  - Total: 4 mapping values per channel (Left & Right sides)
• Single mapping for stackers 1C10-1F10
• Role-based access control (Admin/Operator)
• PLC communication via Snap7
• Excel import/export with multi-sheet support
• Real-time data synchronization
• Professional GUI with progress indicators

Stacker Configuration:
• 1A10: 12 floors × 44 channels × 2 mappings = 1,056 mappings
• 1B10: 9 floors × 39 channels × 2 mappings = 702 mappings
• 1C10: 10 floors × 39 channels × 1 mapping = 390 mappings
• 1D10-1F10: 4 floors × 39 channels × 1 mapping = 156 mappings each

Total System Capacity: 2,616 mapping values

Double Mapping Structure (1A10, 1B10):
Each channel contains:
- Mapping 1: Left (Travel_X, Hoist_Y) + Right (Travel_X, Hoist_Y)
- Mapping 2: Left (Travel_X, Hoist_Y) + Right (Travel_X, Hoist_Y)

Developed for industrial automation systems."""

        messagebox.showinfo("About ASRS Mapping System", about_text)

    def show_help(self):
        """Show help dialog"""
        help_text = """ASRS Mapping System - User Guide

GETTING STARTED:
1. Login with your credentials (admin/admin123 or operator/op123)
2. Select stacker from dropdown (1A10-1F10)
3. Choose floor and channel position
4. For double mapping stackers (1A10, 1B10): Select mapping (1 or 2)
5. Enter position coordinates in New fields
6. Click "Update Values" to save changes

STACKER TYPES:
• Double Mapping (1A10, 1B10): Each channel has 2 mappings
  - Mapping 1: Left + Right sides (4 values total)
  - Mapping 2: Left + Right sides (4 values total)
• Single Mapping (1C10-1F10): Each channel has 1 mapping (Left + Right sides)

USER ROLES:
• Admin: Full access (read/write/import/export/save)
• Operator: Read-only access (read/export only)

PLC OPERATIONS:
1. Click 'Connect to PLC' to establish connection
2. Use 'Read from PLC' to get current position data
3. Use 'Write to PLC' to send position data (Admin only)
4. 'Read All' for bulk operations

FILE OPERATIONS:
• Export Excel: Creates multi-sheet workbook with separate sheets for each stacker
• Import Excel: Loads mapping data from multi-sheet Excel files
• Save/Load Data: Store/retrieve data locally in JSON format

DATA SYNCHRONIZATION:
• Enable "Sync LEFT and RIGHT sides" to automatically copy Travel_X values
• Useful for maintaining symmetry between left and right movements

NAVIGATION TIPS:
• TreeView shows all mapping values for current stacker
• Click on any row in TreeView to load that position's data
• Use Floor, Channel, and Mapping dropdowns to select position
• Status bar shows connection status and current operations

DOUBLE MAPPING WORKFLOW:
1. Select stacker 1A10 or 1B10
2. Choose Floor and Channel
3. Select Mapping 1 or 2
4. Enter Travel_X and Hoist_Y values for both Left and Right
5. Use sync option to automatically match Travel_X values
6. Switch between mappings to configure all values per channel"""

        help_window = tk.Toplevel(self.root)
        help_window.title("ASRS System Help")
        help_window.geometry("700x600")
        help_window.resizable(True, True)

        text_widget = tk.Text(help_window, wrap=tk.WORD, padx=20, pady=20, font=("Arial", 10))
        text_widget.pack(fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(help_window, orient=tk.VERTICAL, command=text_widget.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        text_widget.configure(yscrollcommand=scrollbar.set)

        text_widget.insert(tk.END, help_text)
        text_widget.configure(state=tk.DISABLED)


def main():
    """Main function with login authentication"""
    try:
        print("Starting ASRS Mapping System...")
        print("=" * 50)
        print("ASRS Mapping System v1.0")
        print("Automated Storage & Retrieval System")
        print("Position Mapping Configuration Tool")
        print("=" * 50)

        if not SNAP7_AVAILABLE:
            print("Warning: snap7 library not available. PLC functionality will be disabled.")
        else:
            print("snap7 library loaded successfully. PLC functionality enabled.")

        if not EXCEL_AVAILABLE:
            print("Warning: openpyxl library not available. Excel functionality will be disabled.")
        else:
            print("openpyxl library loaded successfully. Excel functionality enabled.")

        login = LoginWindow()
        authenticated, username, user_role, permissions = login.show()

        if authenticated:
            print(f"User '{username}' logged in successfully as '{user_role}'")

            root = tk.Tk()

            try:
                root.iconbitmap('icon.ico')
            except:
                pass

            app = ASRSMappingSystem(root, username, user_role, permissions)

            scaled_width, scaled_height = app.detect_and_apply_scaling()

            root.update_idletasks()
            x = (root.winfo_screenwidth() // 2) - (scaled_width // 2)
            y = (root.winfo_screenheight() // 2) - (scaled_height // 2)
            root.geometry(f"{scaled_width}x{scaled_height}+{x}+{y}")

            root.minsize(int(1200 * (scaled_width / 1600)), int(700 * (scaled_height / 900)))

            print(f"ASRS Mapping System started successfully for user: {username}")

            root.mainloop()
        else:
            print("Login cancelled or failed. Application closing.")
    except Exception as e:
        print(f"Critical error starting application: {e}")
        import traceback
        traceback.print_exc()
        messagebox.showerror("Startup Error",
                             f"Failed to start ASRS Mapping System:\n\n{str(e)}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nApplication interrupted by user.")
    except Exception as e:
        print(f"\nCritical error: {e}")
        import traceback

        traceback.print_exc()
        try:
            input("Press Enter to exit...")
        except:
            pass