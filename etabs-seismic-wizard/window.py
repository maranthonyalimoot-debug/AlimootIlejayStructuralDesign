"""
window.py - the wizard window (tkinter, which comes with Python).

Used by: main.py (creates WizardWindow(session) and calls run()).
ETABS tables read: none itself. Every button calls a function in wizard_runner.py, which runs the steps.
`shared` keys: edits "user_inputs" (Inputs dialog).

Layout:
    top     model name, "Inputs..." button
    left    list of steps with their status (click one to see its result)
    right   status banner, then tabs: "Results" (key lines), "Messages", one tab per detail table
    bottom  Run this step | Next ▶ | Re-check from here | Export Excel | Export PDF | Export ETABS tables used
            and a status bar ("Reading ETABS..." while a step runs)

No threads on purpose: while a step runs the window waits. That is much easier to debug.
"""

import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import settings
import step_00_preflight
import wizard_runner
from log_file import log
from wizard_runner import STATUS_ICONS, format_value

# Background colour for each status (and text colour for BLOCK, which is dark).
STATUS_BACKGROUND = {
    "PASS": "#C6EFCE",
    "NOTE": "#DDEBF7",
    "WARN": "#FFE699",
    "FAIL": "#FFC7CE",
    "BLOCK": "#C00000",
    "NOT RUN": "#F2F2F2",
}
STATUS_TEXT_COLOR = {"BLOCK": "#FFFFFF"}
STEP_LIST_TEXT_COLOR = {
    "PASS": "#006100", "NOTE": "#1F4E79", "WARN": "#9C5700",
    "FAIL": "#C00000", "BLOCK": "#7F0000", "NOT RUN": "#808080",
}
STRUCTURAL_SYSTEMS = ["Dual system", "Building frame system", "Bearing wall system",
                      "Moment-resisting frame system", "Cantilevered column system"]


def show_error_dialog(title, text):
    """A simple error box, used by main.py when the model cannot be opened (no main window yet)."""
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(title, text)
    root.destroy()


class WizardWindow:
    """The main window. Create it with a session from wizard_runner.new_session(), then call run()."""

    def __init__(self, session):
        self.session = session
        self.current_index = 0
        self.detail_tabs = []                      # frames of the detail-table tabs now shown
        self.inputs_dialog = None                  # the Inputs window, while it is open
        self.input_fields = {}                     # input name -> tkinter variable (Inputs window)
        self.loads_dialog = None                   # the Choose loads window, while it is open
        self.load_fields = {}                      # choice key -> tkinter variable (Choose loads window)
        self.root = tk.Tk()
        self.root.title("ETABS Helper for NSCP 2015 – Seismic")
        self.root.geometry("1300x780")
        self.status_text = tk.StringVar(value="Ready. Press 'Run this step' to start with step 0.")
        self._build_top_bar()
        self._build_bottom_bar()
        self._build_step_list()
        self._build_result_area()
        self.refresh()

    def run(self):
        self.root.mainloop()

    # ========================================================================= building the window
    def _build_top_bar(self):
        top_bar = ttk.Frame(self.root, padding=6)
        top_bar.pack(side="top", fill="x")
        model_name = getattr(self.session["model"], "name", "model")
        ttk.Label(top_bar, text=f"Model:  {model_name}", font=("Segoe UI", 11, "bold")).pack(side="left")
        ttk.Button(top_bar, text="Inputs...", command=self.open_inputs_dialog).pack(side="right")
        ttk.Button(top_bar, text="Choose loads...", command=self.open_loads_dialog).pack(side="right", padx=6)

    def _build_bottom_bar(self):
        status_bar = ttk.Label(self.root, textvariable=self.status_text, relief="sunken", padding=3)
        status_bar.pack(side="bottom", fill="x")
        button_bar = ttk.Frame(self.root, padding=6)
        button_bar.pack(side="bottom", fill="x")
        self.run_button = ttk.Button(button_bar, text="Run this step", command=self.on_run_step)
        self.next_button = ttk.Button(button_bar, text="Next ▶", command=self.on_next)
        self.recheck_button = ttk.Button(button_bar, text="Re-check from here", command=self.on_recheck)
        for button in (self.run_button, self.next_button, self.recheck_button):
            button.pack(side="left", padx=3)
        ttk.Button(button_bar, text="Export ETABS tables used", command=self.on_export_raw).pack(side="right", padx=3)
        ttk.Button(button_bar, text="Export PDF", command=self.on_export_pdf).pack(side="right", padx=3)
        ttk.Button(button_bar, text="Export Excel", command=self.on_export_excel).pack(side="right", padx=3)

    def _build_step_list(self):
        left = ttk.Frame(self.root, padding=6)
        left.pack(side="left", fill="y")
        ttk.Label(left, text="Steps", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        self.step_list = tk.Listbox(left, width=42, activestyle="none", font=("Segoe UI", 10),
                                    exportselection=False)
        self.step_list.pack(fill="y", expand=True)
        self.step_list.bind("<<ListboxSelect>>", self.on_step_clicked)

    def _build_result_area(self):
        right = ttk.Frame(self.root, padding=6)
        right.pack(side="left", fill="both", expand=True)
        self.title_label = ttk.Label(right, text="", font=("Segoe UI", 13, "bold"))
        self.title_label.pack(anchor="w")
        self.banner = tk.Label(right, text="", anchor="w", justify="left", wraplength=860,
                               padx=8, pady=4, font=("Segoe UI", 11, "bold"))
        self.banner.pack(fill="x", pady=(2, 6))
        self.notebook = ttk.Notebook(right)
        self.notebook.pack(fill="both", expand=True)

        lines_frame, self.lines_tree = self._make_table_tab(
            ["Item", "Value", "Unit", "Limit", "Status"], [320, 140, 70, 220, 70])
        self.notebook.add(lines_frame, text="Results")
        messages_frame, self.messages_tree = self._make_table_tab(["Status", "Message"], [70, 900])
        self.notebook.add(messages_frame, text="Messages")

    def _make_table_tab(self, headers, widths_px):
        """A frame holding a Treeview with vertical and horizontal scrollbars."""
        frame = ttk.Frame(self.notebook)
        column_ids = []
        for number in range(len(headers)):
            column_ids.append(f"c{number}")
        tree = ttk.Treeview(frame, columns=column_ids, show="headings")
        for column_id, header, width in zip(column_ids, headers, widths_px):
            tree.heading(column_id, text=header, anchor="w")
            tree.column(column_id, width=width, minwidth=40, stretch=False, anchor="w")
        self._add_scrollbars(frame, tree)
        self._add_status_colors(tree)
        return frame, tree

    def _add_scrollbars(self, frame, tree):
        vertical = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        horizontal = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

    def _add_status_colors(self, tree):
        """Rows tagged "PASS", "WARN"... get the status background colour."""
        for status, color in STATUS_BACKGROUND.items():
            tree.tag_configure(status, background=color,
                               foreground=STATUS_TEXT_COLOR.get(status, "#000000"))

    # ========================================================================= showing results
    def refresh(self):
        """Redraw the step list, the result of the current step and the buttons."""
        self._fill_step_list()
        self._show_current_step()
        self._update_buttons()

    def _fill_step_list(self):
        self.step_list.delete(0, "end")
        for index, step in enumerate(self.session["steps"]):
            status = self._status_of(index)
            self.step_list.insert("end", f" {STATUS_ICONS[status]}  {step.TITLE}")
            self.step_list.itemconfig(index, foreground=STEP_LIST_TEXT_COLOR[status])
        self.step_list.selection_clear(0, "end")
        self.step_list.selection_set(self.current_index)
        self.step_list.see(self.current_index)

    def _status_of(self, index):
        result = self.session["results"][index]
        if result is None:
            return "NOT RUN"
        return result.status

    def _show_current_step(self):
        result = self.session["results"][self.current_index]
        self.title_label.config(text=wizard_runner.step_title(self.session, self.current_index))
        status = self._status_of(self.current_index)
        self._show_banner(status, result)
        self._fill_lines(result)
        self._fill_messages(result)
        self._fill_detail_tabs(result)

    def _show_banner(self, status, result):
        if result is None:
            text = "Not run yet. Press 'Run this step'."
        else:
            text = f"{STATUS_ICONS[status]}  {status}    {wizard_runner.key_message(result)}"
        self.banner.config(text=text, background=STATUS_BACKGROUND[status],
                           foreground=STATUS_TEXT_COLOR.get(status, "#000000"))

    def _fill_lines(self, result):
        self.lines_tree.delete(*self.lines_tree.get_children())
        if result is None:
            return
        for line in result.lines:
            values = [line["label"], format_value(line["value"]), line["unit"],
                      format_value(line["limit"]), line["status"]]
            self.lines_tree.insert("", "end", values=values, tags=(line["status"],))

    def _fill_messages(self, result):
        self.messages_tree.delete(*self.messages_tree.get_children())
        if result is None:
            return
        longest = 0
        for message in result.messages:
            values = [message["status"], message["text"]]
            self.messages_tree.insert("", "end", values=values, tags=(message["status"],))
            longest = max(longest, len(message["text"]))
        # Wide enough for the longest message, so the horizontal scrollbar reaches its end.
        self.messages_tree.column("c1", width=max(900, longest * 8))

    def _fill_detail_tabs(self, result):
        """Remove the old detail-table tabs, then add one tab per table of this result."""
        for frame in self.detail_tabs:
            self.notebook.forget(frame)
            frame.destroy()
        self.detail_tabs = []
        if result is None:
            return
        for table in result.tables:
            self._add_detail_tab(table)

    def _add_detail_tab(self, table):
        widths_px = self._column_widths_px(table)
        frame, tree = self._make_table_tab(table["headers"], widths_px)
        for row in table["rows"]:
            text_values = []
            for value in row:
                text_values.append(format_value(value))
            tree.insert("", "end", values=text_values)
        tab_name = table["title"][:30]
        self.notebook.add(frame, text=tab_name)
        self.detail_tabs.append(frame)

    def _column_widths_px(self, table):
        """About 7 pixels per character of the longest text in each column (60 to 300 px)."""
        widths_px = []
        for column_index, header in enumerate(table["headers"]):
            longest = len(str(header))
            for row in table["rows"][:200]:
                if column_index < len(row):
                    longest = max(longest, len(format_value(row[column_index])))
            widths_px.append(min(max(longest * 7 + 16, 60), 300))
        return widths_px

    def _update_buttons(self):
        result = self.session["results"][self.current_index]
        is_last_step = self.current_index >= len(self.session["steps"]) - 1
        if result is None or result.status == "BLOCK" or is_last_step:
            self.next_button.state(["disabled"])
        else:
            self.next_button.state(["!disabled"])

    # ========================================================================= busy / ready
    def _busy(self, text):
        """Show a message in the status bar and redraw now, before a long ETABS call."""
        self.status_text.set(text)
        self.root.config(cursor="watch")
        self.root.update_idletasks()

    def _ready(self, text):
        self.status_text.set(text)
        self.root.config(cursor="")

    # ========================================================================= button actions
    def on_step_clicked(self, event):
        selection = self.step_list.curselection()
        if not selection:
            return
        self.current_index = selection[0]
        self.refresh()

    def on_run_step(self):
        if not self._check_can_run(self.current_index):
            return
        title = wizard_runner.step_title(self.session, self.current_index)
        self._busy(f"Reading ETABS… running {title}")
        result = wizard_runner.run_step(self.session, self.current_index)
        self._ready(f"{title}: {result.status}")
        self.refresh()

    def on_next(self):
        next_index = self.current_index + 1
        if next_index >= len(self.session["steps"]):
            return
        if self.session["results"][next_index] is None:
            if not self._check_can_run(next_index):
                return
            self.current_index = next_index
            self.on_run_step()                     # a step not run yet is run straight away
        else:
            self.current_index = next_index
            self.refresh()

    def on_recheck(self):
        title = wizard_runner.step_title(self.session, self.current_index)
        if not self._check_can_run(self.current_index):
            return
        self._busy(f"Reading ETABS… re-checking from {title}")
        last_run = wizard_runner.recheck_from(self.session, self.current_index)
        self._ready(f"Re-check done, ran up to step {last_run}.")
        self.refresh()

    def _check_can_run(self, index):
        """Explain why a step cannot run yet (an earlier step not run, or BLOCK). True if it can."""
        if wizard_runner.can_go_to(self.session, index):
            return True
        for earlier_index in range(index):
            result = self.session["results"][earlier_index]
            title = wizard_runner.step_title(self.session, earlier_index)
            if result is None:
                messagebox.showinfo("Not yet", f"Run '{title}' first.")
                return False
            if result.status == "BLOCK":
                messagebox.showwarning("Blocked", f"'{title}' is BLOCK. Fix the model in ETABS, "
                                       f"re-run the analysis, select that step and press 'Re-check from here'.")
                return False
        return False

    # ========================================================================= exports
    def _ask_save_path(self, ending, file_type):
        model_name = getattr(self.session["model"], "name", "model")
        suggested = wizard_runner.report_file_stem(model_name) + ending
        os.makedirs(settings.OUTPUT_FOLDER, exist_ok=True)
        return filedialog.asksaveasfilename(
            parent=self.root, initialdir=settings.OUTPUT_FOLDER,
            initialfile=suggested, defaultextension=os.path.splitext(ending)[1],
            filetypes=[(file_type, "*" + os.path.splitext(ending)[1])])

    def _results_or_warn(self):
        results = wizard_runner.results_that_ran(self.session)
        if not results:
            messagebox.showinfo("Nothing to export", "Run at least one step first.")
        return results

    def on_export_excel(self):
        from export_excel import export_results_excel
        self._export(export_results_excel, "_seismic_checks.xlsx", "Excel workbook")

    def on_export_pdf(self):
        from export_pdf import export_results_pdf
        self._export(export_results_pdf, "_seismic_checks.pdf", "PDF file")

    def _export(self, export_function, ending, file_type):
        """Shared by the Excel and PDF buttons: ask for a file name, write, report."""
        results = self._results_or_warn()
        if not results:
            return
        path = self._ask_save_path(ending, file_type)
        if not path:
            return                                 # the user pressed Cancel
        model_name = getattr(self.session["model"], "name", "model")
        user_inputs = self.session["shared"]["user_inputs"]
        self._busy(f"Writing {path}…")
        try:
            export_function(results, model_name, path, user_inputs)
        except Exception as error:
            self._export_failed(path, error)
            return
        self._ready(f"Saved {path}")
        messagebox.showinfo("Export", f"Saved:\n{path}")

    def on_export_raw(self):
        from export_raw_tables import export_raw_tables
        results = self._results_or_warn()
        if not results:
            return
        path = self._ask_save_path("_etabs_tables_used.xlsx", "Excel workbook")
        if not path:
            return
        self._busy("Reading ETABS… writing the tables used")
        try:
            table_names = export_raw_tables(self.session["model"], results, path)
        except Exception as error:
            self._export_failed(path, error)
            return
        self._ready(f"Saved {len(table_names)} tables to {path}")
        messagebox.showinfo("Export", f"Saved {len(table_names)} tables:\n{path}")

    def _export_failed(self, path, error):
        log(f"Export failed for {path}: {error}")
        self._ready("Export failed.")
        messagebox.showerror("Export failed", f"Could not write {path}:\n{error}\n\n"
                             f"Close the file if it is open in Excel or a PDF viewer, then try again.")

    # ========================================================================= Inputs dialog
    def open_inputs_dialog(self):
        """A small window to edit shared["user_inputs"]."""
        user_inputs = self.session["shared"]["user_inputs"]
        dialog = tk.Toplevel(self.root)
        dialog.title("Inputs")
        dialog.transient(self.root)
        dialog.grab_set()
        # Remembered on the window, so the Save button's method (on_save_inputs) can find them.
        self.inputs_dialog = dialog
        self.input_fields = self._make_input_fields(dialog, user_inputs)
        buttons = ttk.Frame(dialog, padding=8)
        buttons.grid(row=len(self.input_fields) + 1, column=0, columnspan=3, sticky="e")
        ttk.Button(buttons, text="Save", command=self.on_save_inputs).pack(side="right", padx=3)
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(side="right", padx=3)

    def _make_input_fields(self, dialog, user_inputs):
        """One labelled box per input. Returns a dict input name -> tkinter variable."""
        area = user_inputs.get("ground_floor_area_m2")
        fields = {
            "wall_cracking_stress_kPa": tk.StringVar(value=str(user_inputs["wall_cracking_stress_kPa"])),
            "ct_is_in_ft_units": tk.BooleanVar(value=bool(user_inputs["ct_is_in_ft_units"])),
            "seismic_zone": tk.StringVar(value=str(user_inputs["seismic_zone"])),
            "structural_system": tk.StringVar(value=str(user_inputs["structural_system"])),
            "ground_floor_area_m2": tk.StringVar(value="" if area is None else str(area)),
        }
        self._input_row(dialog, 0, "Wall cracking stress", "kPa",
                        ttk.Entry(dialog, textvariable=fields["wall_cracking_stress_kPa"], width=14))
        self._input_row(dialog, 1, "Ct in the ETABS pattern is in ft units", "",
                        ttk.Checkbutton(dialog, variable=fields["ct_is_in_ft_units"]))
        self._input_row(dialog, 2, "Seismic zone", "",
                        ttk.Combobox(dialog, textvariable=fields["seismic_zone"], values=["4", "2"],
                                     width=12, state="readonly"))
        self._input_row(dialog, 3, "Structural system (report only)", "",
                        ttk.Combobox(dialog, textvariable=fields["structural_system"],
                                     values=STRUCTURAL_SYSTEMS, width=30))
        self._input_row(dialog, 4, "Ground floor area (optional)", "m²",
                        ttk.Entry(dialog, textvariable=fields["ground_floor_area_m2"], width=14))
        return fields

    def _input_row(self, dialog, row_number, label, unit, widget):
        ttk.Label(dialog, text=label).grid(row=row_number, column=0, sticky="w", padx=8, pady=4)
        widget.grid(row=row_number, column=1, sticky="w", padx=4, pady=4)
        ttk.Label(dialog, text=unit).grid(row=row_number, column=2, sticky="w", padx=4)

    def on_save_inputs(self):
        """The Save button of the Inputs dialog."""
        new_values = self._read_input_fields(self.input_fields)
        if new_values is None:
            return                                 # a box had a wrong value; the dialog stays open
        user_inputs = self.session["shared"]["user_inputs"]
        user_inputs.update(new_values)
        log(f"User inputs changed: {user_inputs}")
        self.inputs_dialog.destroy()
        self.status_text.set("Inputs saved. Select the first step that uses them and press "
                             "'Re-check from here'.")

    def _read_input_fields(self, fields):
        """Check the typed values. Returns a dict, or None after showing what is wrong."""
        cracking_stress_kPa = _number_or_none(fields["wall_cracking_stress_kPa"].get())
        if cracking_stress_kPa is None or cracking_stress_kPa <= 0:
            messagebox.showerror("Inputs", "Wall cracking stress must be a positive number in kPa, "
                                 "e.g. 3280 for 0.62·√28 MPa.")
            return None
        area_text = fields["ground_floor_area_m2"].get().strip()
        ground_floor_area_m2 = _number_or_none(area_text)
        if area_text != "" and (ground_floor_area_m2 is None or ground_floor_area_m2 <= 0):
            messagebox.showerror("Inputs", "Ground floor area must be a positive number in m², "
                                 "or leave it blank.")
            return None
        return {
            "wall_cracking_stress_kPa": cracking_stress_kPa,
            "ct_is_in_ft_units": bool(fields["ct_is_in_ft_units"].get()),
            "seismic_zone": int(fields["seismic_zone"].get()),
            "structural_system": fields["structural_system"].get().strip(),
            "ground_floor_area_m2": ground_floor_area_m2,
        }


    # ========================================================================= Choose loads dialog
    def open_loads_dialog(self):
        """
        A window with one drop-down per load item (seismic patterns, RS cases, scaled RS combos).
        The lists come from the model (step 0 reads them); each starts at what is used now.
        OK saves your picks in user_inputs["load_selection"] and re-runs from step 0.
        """
        shared = self.session["shared"]
        if "load_options" not in shared:
            messagebox.showinfo("Choose loads", "Run step 0 (Preflight) first, so the wizard can read "
                                "the load patterns, cases and combinations from the model.")
            return
        dialog = tk.Toplevel(self.root)
        dialog.title("Choose loads")
        dialog.transient(self.root)
        dialog.grab_set()
        self.loads_dialog = dialog
        self.load_fields = {}
        row_number = 0
        for choice in step_00_preflight.LOAD_CHOICES:
            self.load_fields[choice["key"]] = self._load_choice_row(dialog, row_number, choice, shared)
            row_number = row_number + 1
        buttons = ttk.Frame(dialog, padding=8)
        buttons.grid(row=row_number, column=0, columnspan=2, sticky="e")
        ttk.Button(buttons, text="OK - re-check", command=self.on_save_loads).pack(side="right", padx=3)
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(side="right", padx=3)

    def _load_choice_row(self, dialog, row_number, choice, shared):
        """One label + drop-down. Returns the tkinter variable that holds the picked name."""
        options = [step_00_preflight.NONE_CHOICE] + list(shared["load_options"][choice["options"]])
        variable = tk.StringVar(value=_current_load_choice(shared, choice["key"]))
        ttk.Label(dialog, text=choice["label"]).grid(row=row_number, column=0, sticky="w", padx=8, pady=4)
        drop_down = ttk.Combobox(dialog, textvariable=variable, values=options, width=34, state="readonly")
        drop_down.grid(row=row_number, column=1, sticky="w", padx=8, pady=4)
        return variable

    def on_save_loads(self):
        """The OK button of the Choose loads window: save the picks and re-check from step 0."""
        load_selection = {}
        for key, variable in self.load_fields.items():
            load_selection[key] = variable.get()
        self.session["shared"]["user_inputs"]["load_selection"] = load_selection
        log(f"Loads chosen: {load_selection}")
        self.loads_dialog.destroy()
        self.current_index = 0
        self._busy("Reading ETABS… re-checking with your chosen loads")
        last_run = wizard_runner.recheck_from(self.session, 0)
        self._ready(f"Loads saved. Re-check done, ran up to step {last_run}.")
        self.refresh()


def _current_load_choice(shared, choice_key):
    """
    What one "Choose loads" drop-down starts at: the name step 0 is using now, else your last pick,
    else "(none)". choice_key is e.g. "pattern_design_x", "rs_y" or "combo_drift_x".
    """
    shared_key_for = {"pattern": "patterns", "rs": "rs_cases", "combo": "scaled_combos"}
    prefix, item = choice_key.split("_", 1)                # "combo_drift_x" -> "combo", "drift_x"
    name_in_use = shared.get(shared_key_for[prefix], {}).get(item, "")
    if name_in_use:
        return name_in_use
    last_pick = (shared["user_inputs"].get("load_selection") or {}).get(choice_key)
    return last_pick or step_00_preflight.NONE_CHOICE


def _number_or_none(text):
    """'3280' -> 3280.0, '' or 'abc' -> None."""
    try:
        return float(str(text).replace(",", "").strip())
    except ValueError:
        return None
