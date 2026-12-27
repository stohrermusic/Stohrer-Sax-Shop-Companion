import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import json
import re

from config import (
    presets_in_file,
    read_json,
    ALL_KEY_HEIGHT_FIELDS, SCREW_SPECS_FILE, KEY_PRESET_FILE,
    save_presets, DEFAULT_SETTINGS, get_ssl_context
)
from ui_dialogs import (
    ImportPresetsWindow, ExportPresetsWindow, ImportTargetWindow, 
    get_unique_name
)

# --- Try to load Serial Data ---
try:
    import serials
    SERIAL_DATA = serials.SERIAL_DATA
    CONN_LETTER_YEARS = serials.CONN_LETTER_YEARS
except ImportError:
    SERIAL_DATA = {}
    CONN_LETTER_YEARS = []

# ==========================================
# HELPER LOGIC
# ==========================================

def _split_serial_series(data):
    """Split a maker's (start_serial, year) list into ascending runs.

    Some manufacturers restarted their serial numbering (Buffet at 1 in
    1950, LeBlanc/Vito at 1 in 1970, Yanagisawa's 1980 format change),
    so a maker's data can hold several ascending series back to back.
    Each run is one numbering series.
    """
    series_list = []
    current = []
    prev_start = None
    for entry in data:
        if prev_start is not None and entry[0] < prev_start:
            series_list.append(current)
            current = []
        current.append(entry)
        prev_start = entry[0]
    if current:
        series_list.append(current)
    return series_list


def _date_in_series(series, serial_num):
    """One series' answer as (year text, first year, last year, past, last
    start), or None if the number comes before the series begins.

    The year text is a range where the chart skips years, and "or later"
    past the series' last entry ("past").
    """
    index = sum(1 for start, _year in series if start <= serial_num) - 1
    if index < 0:
        return None
    start, year = series[index]
    following = series[index + 1][1] if index + 1 < len(series) else None
    past = following is None and serial_num > start
    if isinstance(year, str):
        # an era ("1954-1960") already says how far it runs
        text = year.replace("-", "–")
    elif past:
        text = _("{year} or later").format(year=year)
    elif isinstance(following, int) and following - year > 1 and serial_num > start:
        text = f"{year}–{following}"
    else:
        text = str(year)
    return text, series[0][1], series[-1][1], past, series[-1][0]


def _conn_letter_year(code):
    """The year of a Conn number like C73854, or None outside C00501-R99999.

    The letters sort in year order, so the codes compare as plain text.
    """
    year = None
    if code[0] <= CONN_LETTER_YEARS[-1][0][0]:
        for start, start_year in CONN_LETTER_YEARS:
            if code >= start:
                year = start_year
    return year


def lookup_serial_year(maker, serial_str):
    """Date a serial number, handling makers with restarted numbering.

    A serial can be valid in more than one series — most Buffet serials
    under 30000 exist in both the 1866-1930 and the 1950-1985 numbering.
    The number alone can't say which, so every candidate is reported
    with its series' year span and the tech disambiguates by the horn
    in front of them.

    Match rules per series: a serial at or below the series' last known
    range-start is an "inside" match. Serials beyond it still match
    (production continued past the chart), but those extrapolated
    matches are only shown when NO series contains the serial properly
    — and then only from the series whose last entry is closest below
    the number (Yanagisawa 12791802 follows the 8-digit 1979 entry, not
    the 6-digit series that ended at 235000 in 2000).
    """
    if not maker or not serial_str:
        return ""

    if maker not in SERIAL_DATA:
        return _("Manufacturer data not found.")

    # One number, with or without the marks people write around it
    # ("No. 15000", "265,316", "M 264000 L")
    bare = re.sub(r"[\s,.\-]", "", serial_str)
    if re.search(r"[0-9][xX?*]", bare):
        return _("Enter the full number: hidden digits can't be dated.")
    match = re.fullmatch(r"#?[A-Za-z]{0,4}([0-9]{1,12})[A-Za-z]{0,2}", bare)
    if not match:
        return _("Invalid Serial Number")
    serial_num = int(match.group(1))

    hits = [_date_in_series(series, serial_num) for series in _split_serial_series(SERIAL_DATA[maker])]
    hits = [hit for hit in hits if hit]
    matches = [hit for hit in hits if not hit[3]]
    if hits and not matches:
        matches = [max(hits, key=lambda hit: hit[4])]
    matches = [hit[:3] for hit in matches]

    if maker == "Conn" and CONN_LETTER_YEARS and re.fullmatch(r"[A-Za-z][0-9]{5}", bare):
        code = bare.upper()
        year = _conn_letter_year(code)
        if year is None:
            return _("Conn letter numbers run from C00501 (1963) to R (1972). "
                     "If the letter is stamped apart from the number, enter the number alone.")
        letter_hit = (str(year), CONN_LETTER_YEARS[0][1], CONN_LETTER_YEARS[-1][1])
        # A vintage Conn can have an M beside its number, so M shows both.
        matches = matches + [letter_hit] if code[0] == "M" else [letter_hit]

    if not matches:
        return _("Too old / Unknown")
    if len(matches) == 1:
        return matches[0][0]
    return ("\n" + _("or") + " ").join(
        _("{year} ({first}–{last} series)").format(year=year, first=first, last=last)
        for year, first, last in matches
    )


# ==========================================
# THE MIXIN CLASS
# ==========================================

def convert_height(value, old_unit, new_unit):
    """A key height as the tab holds it (text), converted between mm and inches: four
    decimals in inches, two in mm; text that is not a number, or no change of unit,
    comes back as it was. The Key Heights tab's own rule, shared with the Analyzer's
    Enter heights dialog (2026-11-11)."""
    if new_unit == old_unit:
        return value
    try:
        val = float(str(value).replace(",", "."))          # "3,5", as much of Europe writes it
    except (TypeError, ValueError):
        return value
    if new_unit == "in" and old_unit == "mm":
        return f"{val / 25.4:.4f}"
    if new_unit == "mm" and old_unit == "in":
        return f"{val * 25.4:.2f}"
    return value


def key_height_fields_shown(settings):
    """The key height fields the Key Layout settings show, in ALL_KEY_HEIGHT_FIELDS
    order: what the Key Heights tab lays out, and what the Analyzer's Enter heights
    dialog asks for."""
    layout = settings.get("key_layout", DEFAULT_SETTINGS["key_layout"])
    return [key for key in ALL_KEY_HEIGHT_FIELDS if layout.get(f"show_{key.replace(' ', '_')}", True)]


class LibraryFeaturesMixin:
    """
    This class contains all the logic for the 'Companion' features:
    - Key Height Library
    - Serial Number Lookup
    - Screw Specs
    
    The main App class inherits from this to gain these features.
    """

    # ------------------------------------------------------------------
    # TAB 2: KEY HEIGHT LIBRARY
    # ------------------------------------------------------------------

    def create_key_library_tab(self, parent):
        self.key_field_vars = {} 
        self.key_info_widgets = {} 
        self.key_height_widgets = {} 
        
        preset_frame = tk.Frame(parent, bg=self.root.cget('bg'))
        preset_frame.pack(pady=10)
        
        tk.Button(preset_frame, text=_("Save as Set"), command=self.on_save_key_preset).pack(side="left", padx=5)
        
        tk.Label(preset_frame, text=_("Library:"), bg=self.root.cget('bg')).pack(side="left", padx=(10, 2))
        self.key_library_var = tk.StringVar()
        self.key_library_dropdown = ttk.Combobox(preset_frame, textvariable=self.key_library_var, state="readonly", width=15)
        self.key_library_dropdown.pack(side="left")
        self.key_library_dropdown.bind("<<ComboboxSelected>>", self.on_key_library_selected)
        
        self.key_preset_var = tk.StringVar()
        self.key_preset_menu = ttk.Combobox(preset_frame, textvariable=self.key_preset_var, state="readonly", width=40) 
        self.key_preset_menu.set("Load Key Set")
        self.key_preset_menu.pack(side="left", padx=5)
        self.key_preset_menu.bind("<<ComboboxSelected>>", lambda e: self.on_load_key_preset(self.key_preset_var.get()))
        
        self.key_delete_btn = tk.Button(preset_frame, text=_("Delete Set"), command=self.on_delete_key_preset)
        self.key_delete_btn.pack(side="left", padx=5)
        
        self.update_key_library_dropdown() 

        data_frame = tk.Frame(parent, bg=self.root.cget('bg'), padx=10)
        data_frame.pack(fill="both", expand=True)

        self.horn_info_frame = tk.LabelFrame(data_frame, text=_("Horn Info"), bg=self.root.cget('bg'), padx=5, pady=5)
        self.horn_info_frame.pack(fill="x", pady=5)
        self.horn_info_frame.columnconfigure(1, weight=1)
        
        self.key_height_frame = tk.LabelFrame(data_frame, text=_("Key Heights"), bg=self.root.cget('bg'), padx=5, pady=5)
        self.key_height_frame.pack(fill="x", pady=5)
        self.key_height_frame.columnconfigure(1, weight=1)
        self.key_height_frame.columnconfigure(3, weight=1)
        
        self.create_key_info_widgets()
        self.create_key_height_widgets()
        self.rebuild_key_tab()


    def create_key_info_widgets(self):
        frame = self.horn_info_frame
        self.key_info_widgets = {} 
        
        default_fields = ["Make", "Model", "Size"]
        for i, field in enumerate(default_fields):
            label = tk.Label(frame, text=f"{field}:", bg=self.root.cget('bg'))
            var = tk.StringVar()
            entry = tk.Entry(frame, textvariable=var)
            self.key_field_vars[field.lower()] = var
            self.key_info_widgets[field.lower()] = (label, entry)

        label = tk.Label(frame, text=_("Serial:"), bg=self.root.cget('bg'))
        var = tk.StringVar()
        entry = tk.Entry(frame, textvariable=var)
        self.key_field_vars["serial"] = var
        self.key_info_widgets["serial"] = (label, entry)

        label = tk.Label(frame, text=_("Notes:"), bg=self.root.cget('bg'))
        entry = tk.Text(frame, height=3)
        self.key_field_vars['notes'] = entry
        self.key_info_widgets['notes'] = (label, entry)

    def create_key_height_widgets(self):
        frame = self.key_height_frame
        self.key_height_vars = {} 
        self.key_height_widgets = {}
        
        self.key_unit_var = tk.StringVar(value="mm")
        self.previous_key_unit = "mm"
        unit_frame = tk.Frame(frame, bg=self.root.cget('bg'))
        tk.Label(unit_frame, text=_("Units:"), bg=self.root.cget('bg')).pack(side="left")
        tk.Radiobutton(unit_frame, text=_("mm"), variable=self.key_unit_var, value="mm", bg=self.root.cget('bg'), command=self.on_unit_convert).pack(side="left")
        tk.Radiobutton(unit_frame, text=_("inches"), variable=self.key_unit_var, value="in", bg=self.root.cget('bg'), command=self.on_unit_convert).pack(side="left")
        self.key_height_widgets['units'] = unit_frame 

        for key in ALL_KEY_HEIGHT_FIELDS:
            label = tk.Label(frame, text=f"{key}:", bg=self.root.cget('bg'))
            var = tk.StringVar()
            entry = tk.Entry(frame, textvariable=var, width=10)
            self.key_height_vars[key] = var
            self.key_height_widgets[key] = (label, entry)

    def rebuild_key_tab(self):
        layout_settings = self.settings.get("key_layout", DEFAULT_SETTINGS["key_layout"])

        for widget in self.horn_info_frame.winfo_children():
            widget.grid_remove()

        row = 0
        for field in ["make", "model", "size"]:
            label, entry = self.key_info_widgets[field]
            label.grid(row=row, column=0, sticky='w', padx=5, pady=2)
            entry.grid(row=row, column=1, sticky='ew', padx=5)
            row += 1
        
        if layout_settings.get("show_serial", False):
            label, entry = self.key_info_widgets["serial"]
            label.grid(row=row, column=0, sticky='w', padx=5, pady=2)
            entry.grid(row=row, column=1, sticky='ew', padx=5)
            row += 1
            
        notes_label, notes_entry = self.key_info_widgets["notes"]
        notes_height = 6 if layout_settings.get("large_notes", False) else 3
        notes_entry.config(height=notes_height)
        notes_label.grid(row=row, column=0, sticky='nw', padx=5, pady=2)
        notes_entry.grid(row=row, column=1, sticky='ew', padx=5)

        for widget in self.key_height_frame.winfo_children():
            widget.grid_remove()
            
        row = 0
        self.key_height_widgets['units'].grid(row=row, column=0, columnspan=2, sticky='w', pady=5)
        row += 1
        
        col = 0
        for key in key_height_fields_shown(self.settings):
            label, entry = self.key_height_widgets[key]
            label.grid(row=row, column=col*2, sticky='w', padx=5, pady=2)
            entry.grid(row=row, column=col*2 + 1, sticky='w', padx=5)

            col += 1
            if col > 1:
                col = 0
                row += 1

    def on_unit_convert(self):
        new_unit = self.key_unit_var.get()
        old_unit = self.previous_key_unit

        if new_unit == old_unit:
            return

        for var in self.key_height_vars.values():
            var.set(convert_height(var.get(), old_unit, new_unit))

        self.previous_key_unit = new_unit

    def on_save_key_preset(self):
        name = simpledialog.askstring(_("Save Key Height Set"), _("Enter a name for this set:"))
        if not name:
            return
            
        active_library = self.key_library_var.get()
        if not active_library or active_library == _("All Libraries"):
            # Nothing to select on a new install: ask for one, as Save as Preset does for pads
            active_library = (simpledialog.askstring(_("Library Name"), _("Enter a library name to save to:"),
                                                     initialvalue="My Presets") or "").strip()
            if not active_library:
                return

        make = self.key_field_vars['make'].get()
        model = self.key_field_vars['model'].get()
        size = self.key_field_vars['size'].get()
        
        if not all([make, model, size]):
            messagebox.showwarning(_("Missing Info"), _("Please fill in at least Make, Model, and Size before saving."))
            return

        if active_library not in self.key_presets:
            self.key_presets[active_library] = {}

        data = {
            "make": make,
            "model": model,
            "size": size,
            "serial": self.key_field_vars['serial'].get(),
            "notes": self.key_field_vars['notes'].get("1.0", tk.END).strip(),
            "units": self.key_unit_var.get(),
            "heights": {key: var.get() for key, var in self.key_height_vars.items()}
        }
        
        if name in self.key_presets[active_library]:
            if not messagebox.askyesno(_("Overwrite"), _("A set named '{name}' already exists in this library. Overwrite it?").format(name=name)):
                return
        
        self.key_presets[active_library][name] = data
        if save_presets(self.key_presets, KEY_PRESET_FILE):
            self.update_key_library_dropdown()
            self.key_library_var.set(active_library)
            self.on_key_library_selected()
            messagebox.showinfo(_("Preset Saved"), _("Preset '{name}' saved successfully to '{active_library}'.").format(name=name, active_library=active_library))

    def on_load_key_preset(self, selected_name):
        if not selected_name or selected_name == "Load Key Set":
            return
            
        lib_name = self.key_library_var.get()
        data = None
        
        if lib_name == _("All Libraries"):
            try:
                lib_name, preset_name = selected_name.split("] ", 1)
                lib_name = lib_name[1:]
                if lib_name in self.key_presets and preset_name in self.key_presets[lib_name]:
                    data = self.key_presets[lib_name][preset_name]
            except ValueError:
                return
        else:
            if lib_name in self.key_presets and selected_name in self.key_presets[lib_name]:
                data = self.key_presets[lib_name][selected_name]

        if data:
            self.key_field_vars['make'].set(data.get("make", ""))
            self.key_field_vars['model'].set(data.get("model", ""))
            self.key_field_vars['size'].set(data.get("size", ""))
            
            if 'serial' in self.key_field_vars:
                self.key_field_vars['serial'].set(data.get("serial", ""))
            
            self.key_field_vars['notes'].delete("1.0", tk.END)
            self.key_field_vars['notes'].insert(tk.END, data.get("notes", ""))
            
            unit = data.get("units", "mm")
            self.key_unit_var.set(unit)
            self.previous_key_unit = unit
            
            for key, var in self.key_height_vars.items():
                var.set(data.get("heights", {}).get(key, ""))
            
    def on_delete_key_preset(self):
        selected_lib = self.key_library_var.get()

        # Delete empty library
        if (selected_lib != _("All Libraries")
                and selected_lib in self.key_presets
                and not self.key_presets[selected_lib]):
            if messagebox.askyesno(_("Delete Library"),
                    _("Are you sure you want to delete the empty library '{selected_lib}'?").format(selected_lib=selected_lib)):
                del self.key_presets[selected_lib]
                save_presets(self.key_presets, KEY_PRESET_FILE)
                self.update_key_library_dropdown()
                messagebox.showinfo(_("Library Deleted"), _("Library '{selected_lib}' deleted.").format(selected_lib=selected_lib))
            return

        # Delete individual preset
        selected_preset = self.key_preset_var.get()

        if not selected_preset or selected_preset == "Load Key Set":
            messagebox.showwarning(_("Delete Error"), _("Please load a set to delete."))
            return

        if selected_lib == _("All Libraries"):
            try:
                selected_lib, selected_preset = selected_preset.split("] ", 1)
                selected_lib = selected_lib[1:]
            except ValueError:
                messagebox.showerror(_("Delete Error"), _("Cannot delete from 'All Libraries' view. Please select the specific library first."))
                return

        if messagebox.askyesno(_("Delete Key Height Set"), _("Are you sure you want to delete the set '{selected_preset}' from the '{selected_lib}' library?").format(selected_preset=selected_preset, selected_lib=selected_lib)):
            del self.key_presets[selected_lib][selected_preset]
            if save_presets(self.key_presets, KEY_PRESET_FILE):
                self.on_key_library_selected()
                # Clear the form
                for var in self.key_field_vars.values():
                    if isinstance(var, tk.StringVar):
                        var.set("")
                self.key_field_vars['notes'].delete("1.0", tk.END)
                for var in self.key_height_vars.values():
                    var.set("")
                messagebox.showinfo(_("Preset Deleted"), _("Preset '{selected_preset}' deleted.").format(selected_preset=selected_preset))

    def on_key_library_selected(self, event=None):
        lib_name = self.key_library_var.get()
        preset_list = []
        if lib_name == _("All Libraries"):
            for library, presets in sorted(self.key_presets.items()):
                for name in sorted(presets.keys()):
                    preset_list.append(f"[{library}] {name}")
        else:
            preset_list = sorted(self.key_presets.get(lib_name, {}).keys())

        self.key_preset_menu['values'] = preset_list
        self.key_preset_menu.set("Load Key Set")

        # Toggle delete button: "Delete Library" when library is empty
        if (lib_name != _("All Libraries")
                and lib_name in self.key_presets
                and not self.key_presets[lib_name]):
            self.key_delete_btn.config(text=_("Delete Library"))
        else:
            self.key_delete_btn.config(text=_("Delete Set"))

        # Remember last used library
        self.settings["last_key_library"] = lib_name

    def update_key_library_dropdown(self):
        lib_names = [_("All Libraries")] + sorted(self.key_presets.keys())
        self.key_library_dropdown['values'] = lib_names
        if "My Presets" in lib_names:
            self.key_library_var.set("My Presets")
        else:
            self.key_library_var.set(_("All Libraries"))
        self.on_key_library_selected()
    
    def on_import_key_sets(self):
        filepath = filedialog.askopenfilename(
            title=_("Import Key Height Sets"),
            filetypes=((_("JSON files"), "*.json"), (_("All files"), "*.*")),
            initialdir=self.settings.get("last_output_dir", "")
        )
        if not filepath:
            return
        try:
            imported_presets = read_json(filepath)
            if not isinstance(imported_presets, dict):
                raise TypeError("File is not a valid key height set file.")
            imported_presets = presets_in_file(
                imported_presets, lambda p: isinstance(p, dict) and ("heights" in p or "make" in p))
            
            target_lib = ImportTargetWindow(self.root, list(self.key_presets.keys())).get_target_library()
            if not target_lib:
                return 

            if target_lib not in self.key_presets:
                self.key_presets[target_lib] = {}

            ImportPresetsWindow(self.root, self.key_presets[target_lib], imported_presets, KEY_PRESET_FILE, self.key_preset_menu, self, "Key Height Set", save_data=self.key_presets)

        except Exception as e:
            messagebox.showerror(_("Import Error"), _("Could not import key sets:\n{e}").format(e=e))

    def on_import_matts_key_heights(self):
        """Fetch key height presets from stohrermusic.com and import with (Matt's) suffix."""
        import urllib.request
        import urllib.error

        MATTS_KEYS_URL = "https://www.stohrermusic.com/data/key_height_library.json"
        LIBRARY_NAME = "Matt's Library"

        try:
            req = urllib.request.Request(MATTS_KEYS_URL, headers={"User-Agent": "StohrerSaxShopCompanion"})
            with urllib.request.urlopen(req, timeout=10, context=get_ssl_context()) as resp:
                web_data = json.loads(resp.read().decode("utf-8"))
        except (urllib.error.URLError, urllib.error.HTTPError, OSError) as e:
            messagebox.showerror(_("Connection Error"),
                _("Could not fetch key heights from stohrermusic.com:\n\n{e}").format(e=e))
            return
        except (json.JSONDecodeError, ValueError) as e:
            messagebox.showerror(_("Data Error"),
                _("Invalid data received from server:\n\n{e}").format(e=e))
            return

        if not isinstance(web_data, dict) or not web_data:
            messagebox.showinfo(_("No Data"), _("No key height data found on the server."))
            return

        # Flatten all libraries from web into a single list of presets
        all_presets = {}
        for library_name, presets in web_data.items():
            if not isinstance(presets, dict):
                continue
            for preset_name, preset_data in presets.items():
                if isinstance(preset_data, dict):
                    all_presets[preset_name] = preset_data

        if not all_presets:
            messagebox.showinfo(_("No Data"), _("No key height presets found on the server."))
            return

        # Check if Matt's Library already exists with any entries
        existing_matts = []
        if LIBRARY_NAME in self.key_presets:
            existing_matts = list(self.key_presets[LIBRARY_NAME].keys())

        if existing_matts:
            overwrite = messagebox.askyesno(_("Overwrite Existing?"),
                _("Matt's Library already has {n} preset(s).\n\n"
                  "Overwrite with latest from web?").format(n=len(existing_matts)))
            if not overwrite:
                return

        # Import into Matt's Library: sets of the same name are replaced, any other the user keeps there stays
        self.key_presets.setdefault(LIBRARY_NAME, {}).update(all_presets)
        count = len(all_presets)

        if count > 0:
            save_presets(self.key_presets, KEY_PRESET_FILE)
            self.update_key_library_dropdown()
            messagebox.showinfo(_("Import Complete"),
                _("Imported {count} key height preset(s) into \"{lib}\".").format(count=count, lib=LIBRARY_NAME))
        else:
            messagebox.showinfo(_("No Data"), _("No presets found to import."))

    def on_export_key_sets(self):
        ExportPresetsWindow(self.root, self.key_presets, "Key Height Sets", "key_height_export.json", True)


    # ------------------------------------------------------------------
    # TAB 3: SERIAL LOOKUP
    # ------------------------------------------------------------------

    def create_serial_lookup_tab(self, parent):
        # Main layout
        frame = tk.Frame(parent, bg=self.root.cget('bg'), padx=20, pady=20)
        frame.pack(expand=True, fill='both')
        
        # Title
        tk.Label(frame, text=_("Saxophone Serial Number Lookup"), font=("Helvetica", 16, "bold"), bg=self.root.cget('bg')).pack(pady=(0, 20))
        
        # Controls Frame
        controls_frame = tk.Frame(frame, bg=self.root.cget('bg'))
        controls_frame.pack(fill='x', pady=10)
        
        # Maker Dropdown
        tk.Label(controls_frame, text=_("Manufacturer:"), font=("Helvetica", 12), bg=self.root.cget('bg')).grid(row=0, column=0, sticky='e', padx=10, pady=10)
        
        self.serial_maker_var = tk.StringVar()
        makers = sorted(list(SERIAL_DATA.keys())) if SERIAL_DATA else ["No Data Found"]
        self.serial_maker_dropdown = ttk.Combobox(controls_frame, textvariable=self.serial_maker_var, values=makers, state="readonly", width=25, font=("Helvetica", 12))
        if makers:
            self.serial_maker_dropdown.current(0)
        self.serial_maker_dropdown.grid(row=0, column=1, sticky='w', padx=10, pady=10)
        
        # Serial Entry
        tk.Label(controls_frame, text=_("Serial Number:"), font=("Helvetica", 12), bg=self.root.cget('bg')).grid(row=1, column=0, sticky='e', padx=10, pady=10)
        
        self.serial_entry_var = tk.StringVar()
        self.serial_entry_var.trace("w", self.on_serial_change) # Auto-update on type
        entry = tk.Entry(controls_frame, textvariable=self.serial_entry_var, width=25, font=("Helvetica", 12))
        entry.grid(row=1, column=1, sticky='w', padx=10, pady=10)
        
        # Result Display
        self.serial_result_label = tk.Label(frame, text=_("Enter a serial number..."), font=("Helvetica", 24, "bold"), bg=self.root.cget('bg'), fg="#0000A0", wraplength=580, justify="center")
        self.serial_result_label.pack(pady=40)
        # After the label exists: choosing the first maker above already sets the variable.
        self.serial_maker_var.trace_add("write", self.on_serial_change)
        
        # Disclaimer
        disclaimer = "Note: Dates are approximate based on available charts. Ranges represent the start of that production year."
        tk.Label(frame, text=disclaimer, font=("Helvetica", 9, "italic"), bg=self.root.cget('bg'), wraplength=400).pack(side='bottom', pady=20)

    def on_serial_change(self, *args):
        maker = self.serial_maker_var.get()
        serial = self.serial_entry_var.get()
        
        if not serial:
            self.serial_result_label.config(text=_("Enter a serial number..."))
            return
            
        year = lookup_serial_year(maker, serial)
        self.serial_result_label.config(text=year)


    # ------------------------------------------------------------------
    # TAB 4: SCREW SPECS
    # ------------------------------------------------------------------

    def create_screw_specs_tab(self, parent):
        # Note: self.screw_data is already loaded in __init__ of main

        # --- Main Layout ---
        main_frame = tk.Frame(parent, bg=self.root.cget('bg'), padx=20, pady=20)
        main_frame.pack(expand=True, fill='both')

        title_label = tk.Label(main_frame, text=_("Screw & Rod Specifications"), font=("Helvetica", 16, "bold"), bg=self.root.cget('bg'))
        title_label.pack(pady=(0, 15))

        # Getting-started hint: shown only when the library is empty (e.g. a fresh
        # install has no screw_specs.json yet). Packed/unpacked by update_screw_maker_list().
        self.screw_empty_hint = tk.Label(
            main_frame,
            text=_("No specs loaded yet. Use File > Import Matt's Specs to download the reference "
                   "library from stohrermusic.com, or choose (add new) below to enter your own."),
            font=("Helvetica", 11, "italic"),
            bg=self.root.cget('bg'),
            wraplength=640,
            justify="center",
        )

        # --- Controls Frame ---
        controls_frame = tk.Frame(main_frame, bg=self.root.cget('bg'))
        controls_frame.pack(fill='x', pady=5)
        controls_frame.columnconfigure(1, weight=1)
        self.screw_controls_frame = controls_frame

        # Maker Dropdown
        tk.Label(controls_frame, text=_("Manufacturer:"), font=("Helvetica", 12), bg=self.root.cget('bg')).grid(row=0, column=0, sticky='e', padx=10, pady=5)
        
        self.screw_maker_var = tk.StringVar()
        self.screw_maker_dropdown = ttk.Combobox(controls_frame, textvariable=self.screw_maker_var, state="normal", width=25, font=("Helvetica", 12))
        self.screw_maker_dropdown.grid(row=0, column=1, sticky='w', padx=10, pady=5)
        self.screw_maker_dropdown.bind("<<ComboboxSelected>>", self.on_screw_maker_change)

        # Model Dropdown
        tk.Label(controls_frame, text=_("Model:"), font=("Helvetica", 12), bg=self.root.cget('bg')).grid(row=1, column=0, sticky='e', padx=10, pady=5)
        
        self.screw_model_var = tk.StringVar()
        self.screw_model_dropdown = ttk.Combobox(controls_frame, textvariable=self.screw_model_var, state="normal", width=25, font=("Helvetica", 12))
        self.screw_model_dropdown.grid(row=1, column=1, sticky='w', padx=10, pady=5)
        self.screw_model_dropdown.bind("<<ComboboxSelected>>", self.on_screw_model_change)

        # --- Specs Frame (New Grid Layout) ---
        specs_frame = tk.LabelFrame(main_frame, text=_("OEM Specifications"), bg=self.root.cget('bg'), font=("Helvetica", 10, "bold"), padx=10, pady=10)
        specs_frame.pack(fill='both', expand=True, pady=10)
        
        # Headers
        tk.Label(specs_frame, text=_("Threads / Pitch"), font=("Helvetica", 9, "bold"), bg=self.root.cget('bg')).grid(row=0, column=1, padx=5, pady=(0,5))
        tk.Label(specs_frame, text=_("Dia / Desc"), font=("Helvetica", 9, "bold"), bg=self.root.cget('bg')).grid(row=0, column=2, padx=5, pady=(0,5))

        # We will store all the Entry variables in a dictionary for easy saving/loading
        self.screw_vars = {}

        # Define the rows. Structure: (Label Text, Key_Prefix)
        rows = [
            ("Neck Receiver Screw", "neck_screw"), 
            ("Hinge Rod Tiny",   "hinge_tiny"),
            ("Hinge Rod Small",  "hinge_small"),
            ("Hinge Rod Medium", "hinge_med"),
            ("Hinge Rod Large",  "hinge_lrg"),
            ("Pivot Screw Small","pivot_small"),
            ("Pivot Screw Large","pivot_lrg"),
        ]

        row_idx = 1
        for label_text, prefix in rows:
            # Label
            tk.Label(specs_frame, text=f"{label_text}:", font=("Helvetica", 10), bg=self.root.cget('bg')).grid(row=row_idx, column=0, sticky='e', padx=5, pady=2)
            
            # Thread Entry
            th_var = tk.StringVar()
            self.screw_vars[f"{prefix}_th"] = th_var
            tk.Entry(specs_frame, textvariable=th_var, width=15).grid(row=row_idx, column=1, padx=5, pady=2)
            
            # Dia/Desc Entry
            dia_var = tk.StringVar()
            self.screw_vars[f"{prefix}_dia"] = dia_var
            tk.Entry(specs_frame, textvariable=dia_var, width=25).grid(row=row_idx, column=2, padx=5, pady=2)
            
            row_idx += 1

        # Misc Fields (Full width)
        misc_rows = [("Misc 1", "misc1"), ("Misc 2", "misc2")]
        for label_text, key in misc_rows:
            tk.Label(specs_frame, text=f"{label_text}:", font=("Helvetica", 10), bg=self.root.cget('bg')).grid(row=row_idx, column=0, sticky='e', padx=5, pady=2)
            m_var = tk.StringVar()
            self.screw_vars[key] = m_var
            tk.Entry(specs_frame, textvariable=m_var).grid(row=row_idx, column=1, columnspan=2, sticky='ew', padx=5, pady=2)
            row_idx += 1

        # Notes (Text Area)
        tk.Label(specs_frame, text=_("Notes:"), font=("Helvetica", 10), bg=self.root.cget('bg')).grid(row=row_idx, column=0, sticky='ne', padx=5, pady=5)
        self.screw_notes_text = tk.Text(specs_frame, height=4, font=("Helvetica", 10), width=40)
        self.screw_notes_text.grid(row=row_idx, column=1, columnspan=2, sticky='ew', padx=5, pady=5)
        
        # Configure grid resizing
        specs_frame.columnconfigure(2, weight=1)

        # --- Buttons ---
        btn_frame = tk.Frame(main_frame, bg=self.root.cget('bg'))
        btn_frame.pack(pady=10)
        
        tk.Button(btn_frame, text=_("Save / Update Spec"), command=self.save_screw_spec, font=("Helvetica", 11, "bold")).pack(side="left", padx=10)
        tk.Button(btn_frame, text=_("Delete Spec"), command=self.delete_screw_spec, font=("Helvetica", 11), fg="red").pack(side="right", padx=10)

        # Initialize Dropdowns
        self.update_screw_maker_list()

    def update_screw_maker_list(self):
        makers = sorted(list(self.screw_data.keys()))
        # Add the "(add new)" option at the very top
        self.screw_maker_dropdown['values'] = ["(add new)"] + makers

        # Show the getting-started hint only while the library is empty. Guarded with
        # hasattr because this can be called after an import even when the Screw Specs
        # tab was never built (it's a hideable tab).
        if hasattr(self, "screw_empty_hint"):
            if makers:
                self.screw_empty_hint.pack_forget()
            else:
                self.screw_empty_hint.pack(before=self.screw_controls_frame, pady=(0, 10))
        
    def on_screw_maker_change(self, event=None):
        maker = self.screw_maker_var.get()
        
        # If user selects the placeholder, clear the field for typing
        if maker == "(add new)":
            self.screw_maker_var.set("")
            self.screw_model_dropdown['values'] = []
            self.screw_model_var.set("")
            
            # Clear all entry fields
            for var in self.screw_vars.values():
                var.set("")
            self.screw_notes_text.delete("1.0", tk.END)
            return

        if maker in self.screw_data:
            models = sorted(list(self.screw_data[maker].keys()))
            self.screw_model_dropdown['values'] = ["(add new)"] + models
            self.screw_model_dropdown.set("(add new)")
            
            # Clear data fields until a valid model is picked
            for var in self.screw_vars.values():
                var.set("")
            self.screw_notes_text.delete("1.0", tk.END)
    
    def on_screw_model_change(self, event=None):
        maker = self.screw_maker_var.get()
        model = self.screw_model_var.get()
        
        # Handle the placeholder
        if model == "(add new)":
            self.screw_model_var.set("")
            for var in self.screw_vars.values():
                var.set("")
            self.screw_notes_text.delete("1.0", tk.END)
            return

        if maker in self.screw_data and model in self.screw_data[maker]:
            data = self.screw_data[maker][model]
            
            # Load each variable from the data dictionary
            for key, var in self.screw_vars.items():
                var.set(data.get(key, ""))
                
            self.screw_notes_text.delete("1.0", tk.END)
            self.screw_notes_text.insert("1.0", data.get("notes", ""))

    def save_screw_spec(self):
        maker = self.screw_maker_var.get().strip()
        model = self.screw_model_var.get().strip()
        
        if maker == "(add new)" or model == "(add new)":
            messagebox.showwarning(_("Invalid Name"), _("Please type a real name for the Manufacturer and Model."))
            return
        
        if not maker or not model:
            messagebox.showwarning(_("Missing Info"), _("Please enter both a Manufacturer and a Model."))
            return
            
        if maker not in self.screw_data:
            self.screw_data[maker] = {}

        # Build the data dictionary dynamically from our variable map
        spec_data = {}
        for key, var in self.screw_vars.items():
            spec_data[key] = var.get()
            
        spec_data["notes"] = self.screw_notes_text.get("1.0", tk.END).strip()

        self.screw_data[maker][model] = spec_data
        
        if save_presets(self.screw_data, SCREW_SPECS_FILE):
            messagebox.showinfo(_("Saved"), _("Specs for {maker} {model} saved.").format(maker=maker, model=model))
            self.update_screw_maker_list()
            self.screw_maker_var.set(maker)
            self.on_screw_maker_change()
            self.screw_model_var.set(model)
            self.on_screw_model_change()

    def delete_screw_spec(self):
        maker = self.screw_maker_var.get()
        model = self.screw_model_var.get()
        
        if maker in self.screw_data and model in self.screw_data[maker]:
            if messagebox.askyesno(_("Confirm Delete"), _("Delete specs for {maker} {model}?").format(maker=maker, model=model)):
                del self.screw_data[maker][model]
                if not self.screw_data[maker]:
                    del self.screw_data[maker]
                
                save_presets(self.screw_data, SCREW_SPECS_FILE)
                self.update_screw_maker_list()
                self.screw_maker_var.set("")
                self.screw_model_var.set("")
                for var in self.screw_vars.values():
                    var.set("")
                self.screw_notes_text.delete("1.0", tk.END)

    def on_import_matts_specs(self):
        """Fetch screw specs from stohrermusic.com and import with (Matt's) suffix."""
        import urllib.request
        import urllib.error

        MATTS_SPECS_URL = "https://www.stohrermusic.com/data/screw_specs.json"
        SUFFIX = " (Matt's)"

        try:
            req = urllib.request.Request(MATTS_SPECS_URL, headers={"User-Agent": "StohrerSaxShopCompanion"})
            with urllib.request.urlopen(req, timeout=10, context=get_ssl_context()) as resp:
                web_data = json.loads(resp.read().decode("utf-8"))
        except (urllib.error.URLError, urllib.error.HTTPError, OSError) as e:
            messagebox.showerror(_("Connection Error"),
                _("Could not fetch specs from stohrermusic.com:\n\n{e}").format(e=e))
            return
        except (json.JSONDecodeError, ValueError) as e:
            messagebox.showerror(_("Data Error"),
                _("Invalid data received from server:\n\n{e}").format(e=e))
            return

        if not isinstance(web_data, dict) or not web_data:
            messagebox.showinfo(_("No Data"), _("No specs found on the server."))
            return

        # Check if any Matt's specs already exist locally
        existing_matts = []
        for maker, models in web_data.items():
            if not isinstance(models, dict):
                continue
            for model in models:
                matts_name = model + SUFFIX
                if maker in self.screw_data and matts_name in self.screw_data[maker]:
                    existing_matts.append(f"{maker} - {matts_name}")

        if existing_matts:
            overwrite = messagebox.askyesno(_("Overwrite Existing?"),
                _("{n} Matt's spec(s) already exist locally:\n\n").format(n=len(existing_matts))
                + "\n".join(existing_matts[:10])
                + ("\n..." if len(existing_matts) > 10 else "")
                + _("\n\nOverwrite with latest from web?"))
            if not overwrite:
                return

        # Import specs with (Matt's) suffix
        count = 0
        for maker, models in web_data.items():
            if not isinstance(models, dict):
                continue
            if maker not in self.screw_data:
                self.screw_data[maker] = {}
            for model, spec_data in models.items():
                if not isinstance(spec_data, dict):
                    continue
                matts_name = model + SUFFIX
                self.screw_data[maker][matts_name] = spec_data
                count += 1

        if count > 0:
            save_presets(self.screw_data, SCREW_SPECS_FILE)
            self.update_screw_maker_list()
            messagebox.showinfo(_("Import Complete"),
                _("Imported {count} spec(s) from Matt's library.").format(count=count))
        else:
            messagebox.showinfo(_("No Data"), _("No specs found to import."))

    def on_export_screw_specs(self):
        ExportPresetsWindow(self.root, self.screw_data, "Screw Specs", "screw_specs_export.json", False)

    def on_import_screw_specs(self):
        filepath = filedialog.askopenfilename(
            title=_("Import Screw Specs"),
            filetypes=((_("JSON files"), "*.json"), (_("All files"), "*.*")),
            initialdir=self.settings.get("last_output_dir", "")
        )
        if not filepath:
            return
            
        try:
            imported_data = read_json(filepath)
            
            if not isinstance(imported_data, dict):
                raise TypeError("Invalid JSON structure")

            flat_options = {}
            for k, v in imported_data.items():
                # DETECT FLAT EXPORT: Check if key looks like "[Maker] Model"
                if k.startswith("[") and "] " in k:
                    # It is a flat export, use the key as-is (but strip brackets for display later if needed)
                    # We store it directly because it's already unique
                    # We normalize it to our internal separator for consistency
                    try:
                        maker_part, model_part = k.split("] ", 1)
                        maker = maker_part[1:] # remove leading [
                        flat_options[f"{maker}::{model_part}"] = v
                    except ValueError:
                        # Fallback if split fails
                        flat_options[k] = v
                
                # DETECT NESTED LIBRARY: Standard nested format
                elif isinstance(v, dict):
                    maker = k
                    models = v
                    for model, data in models.items():
                        flat_options[f"{maker}::{model}"] = data
            
            if not flat_options:
                messagebox.showinfo(_("Import"), _("No specs found in file."))
                return

            top = tk.Toplevel(self.root)
            top.title(_("Import Screw Specs"))
            top.geometry("400x500")
            top.transient(self.root)
            top.grab_set()
            
            # 1. Create Bottom Frame for Button (Pack FIRST so it sticks to bottom)
            btn_frame = tk.Frame(top)
            btn_frame.pack(side="bottom", fill="x", pady=10)
            
            # 2. Setup Scrollable Area in remaining space
            canvas = tk.Canvas(top)
            scrollbar = tk.Scrollbar(top, orient="vertical", command=canvas.yview)
            scroll_frame = tk.Frame(canvas)
            
            scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
            canvas.configure(yscrollcommand=scrollbar.set)
            
            tk.Label(top, text=_("Select specs to import:"), pady=10).pack(side="top")
            
            canvas.pack(side="left", fill="both", expand=True, padx=10)
            scrollbar.pack(side="right", fill="y")
            
            vars_dict = {}
            
            for key in sorted(flat_options.keys()):
                if "::" in key:
                    maker, model = key.split("::", 1)
                    display_text = f"[{maker}] {model}"
                else:
                    display_text = key
                    
                var = tk.BooleanVar(value=True)
                vars_dict[key] = var
                tk.Checkbutton(scroll_frame, text=display_text, variable=var).pack(anchor='w')
                
            def do_import():
                count = 0
                for key, var in vars_dict.items():
                    if var.get():
                        if "::" in key:
                            maker, model = key.split("::", 1)
                        else:
                            # Fallback logic if key format is weird
                            maker = "Imported"
                            model = key
                            
                        spec_data = flat_options[key]
                        
                        if maker not in self.screw_data:
                            self.screw_data[maker] = {}
                        
                        # Use get_unique_name to prevent overwrite
                        final_model_name = get_unique_name(model, self.screw_data[maker])
                        
                        self.screw_data[maker][final_model_name] = spec_data
                        count += 1
                
                save_presets(self.screw_data, SCREW_SPECS_FILE)
                self.update_screw_maker_list() 
                messagebox.showinfo(_("Success"), _("Imported {count} specs.").format(count=count))
                top.destroy()
            
            # Pack button into the bottom frame
            tk.Button(btn_frame, text=_("Import Selected"), command=do_import, font=("Helvetica", 10, "bold")).pack()
            
        except Exception as e:
            messagebox.showerror(_("Import Error"), _("Failed to import:\n{e}").format(e=e))
