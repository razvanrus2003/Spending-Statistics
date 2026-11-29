"""Desktop interface for the Revolut spending importer."""

from pathlib import Path
import tkinter as tk
from tkinter import colorchooser, filedialog, messagebox, ttk
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from reports import ReportStore
from spending import Catalog, ImportSession, Tags, read_statement


SURFACE = "#FFFFFF"
BACKGROUND = "#F3F6FA"
INK = "#172842"
MUTED = "#53657E"
ACCENT = "#2563EB"
LINE = "#D7E0ED"
FILE_ERRORS = (OSError, ValueError, BadZipFile, InvalidFileException)


def configure_style(root):
    root.option_add("*Font", ("Segoe UI", 10))
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", font=("Segoe UI", 10), foreground=INK, background=BACKGROUND)
    style.configure("Panel.TFrame", background=SURFACE)
    style.configure("Panel.TLabel", background=SURFACE)
    style.configure("Title.TLabel", font=("Segoe UI", 21, "bold"))
    style.configure("Heading.TLabel", background=SURFACE, font=("Segoe UI", 15, "bold"))
    style.configure("Amount.TLabel", background=SURFACE, font=("Segoe UI", 19, "bold"))
    style.configure("Muted.TLabel", foreground=MUTED)
    style.configure("PanelMuted.TLabel", foreground=MUTED, background=SURFACE)
    style.configure("TButton", padding=(12, 7), background=SURFACE, bordercolor=LINE, focusthickness=2)
    style.map("TButton", background=[("active", "#EAF0FA")], bordercolor=[("focus", ACCENT)])
    style.configure("Primary.TButton", background=ACCENT, foreground=SURFACE, bordercolor=ACCENT)
    style.map("Primary.TButton", background=[("disabled", LINE), ("active", "#164CC7"), ("!disabled", ACCENT)],
              foreground=[("disabled", MUTED), ("!disabled", SURFACE)], bordercolor=[("focus", INK)])
    style.configure("Panel.TCheckbutton", background=SURFACE, padding=2)
    style.map("Panel.TCheckbutton", background=[("active", SURFACE)], focuscolor=[("focus", ACCENT)])
    style.configure("TEntry", padding=6, bordercolor=LINE)
    style.map("TEntry", bordercolor=[("focus", ACCENT)])
    style.configure("TCombobox", padding=5)
    style.configure("Horizontal.TProgressbar", background=ACCENT, troughcolor=LINE, bordercolor=LINE)


def modal(parent, title):
    window = tk.Toplevel(parent)
    window.withdraw()
    window.title(title)
    window.transient(parent)
    window.configure(background=BACKGROUND)
    return window


def center(window, parent, width, height):
    width = min(width, window.winfo_screenwidth() - 32)
    height = min(height, window.winfo_screenheight() - 80)
    x = max(0, min(parent.winfo_rootx() + (parent.winfo_width() - width) // 2,
                   window.winfo_screenwidth() - width - 16))
    y = max(0, min(parent.winfo_rooty() + (parent.winfo_height() - height) // 2,
                   window.winfo_screenheight() - height - 56))
    window.geometry(f"{width}x{height}+{x}+{y}")
    window.deiconify()
    window.wait_visibility()
    window.grab_set()


def money(amount, currency, signed=False):
    return f"{amount:{'+' if signed else ''},.2f} {currency}"


def file_error(parent, error):
    detail = str(error)
    if isinstance(error, PermissionError):
        detail += "\n\nClose any open report in Excel and check that the output folder is writable."
    messagebox.showerror("Could not complete the operation", detail, parent=parent)


class TagPicker(ttk.Frame):
    def __init__(self, parent, names, select):
        super().__init__(parent, style="Panel.TFrame")
        self.names = names
        self.select = select
        self.query = tk.StringVar(self)
        self.entry = ttk.Entry(self, textvariable=self.query)
        self.entry.grid(row=0, column=0, sticky="ew")
        ttk.Button(self, text="Choose", command=self.toggle).grid(row=0, column=1, padx=(5, 0))
        ttk.Button(self, text="Use or create", command=self.use).grid(row=0, column=2, padx=(5, 0))
        self.columnconfigure(0, weight=1)
        self.suggestions = tk.Listbox(
            self, height=4, activestyle="none", exportselection=False, takefocus=False,
            foreground=INK, background=SURFACE, highlightbackground=LINE,
            selectbackground=ACCENT, selectforeground=SURFACE,
        )
        self.query.trace_add("write", self.update_list)
        self.entry.bind("<Down>", lambda _: self.move(1))
        self.entry.bind("<Up>", lambda _: self.move(-1))
        self.entry.bind("<Return>", lambda _: (self.use(), "break")[1])
        self.suggestions.bind("<ButtonRelease-1>", self.pick_with_mouse)

    def matches(self):
        search = self.query.get().strip().casefold()
        return sorted((name for name in self.names() if search in name.casefold()), key=str.casefold)

    def update_list(self, *_):
        matches = self.matches()
        self.suggestions.delete(0, tk.END)
        if matches:
            self.suggestions.insert(tk.END, *matches)
            self.suggestions.grid(row=1, column=0, columnspan=3, sticky="ew")
        else:
            self.close()

    def close(self):
        was_open = bool(self.suggestions.winfo_manager())
        self.suggestions.grid_remove()
        return was_open

    def toggle(self):
        if not self.close():
            self.update_list()
            self.entry.focus_set()

    def move(self, step):
        if not self.suggestions.winfo_manager():
            self.update_list()
        count = self.suggestions.size()
        if count:
            selected = self.suggestions.curselection()
            index = (selected[0] + step) % count if selected else (0 if step > 0 else count - 1)
            self.suggestions.selection_clear(0, tk.END)
            self.suggestions.selection_set(index)
            self.suggestions.see(index)
        return "break"

    def pick_with_mouse(self, event):
        index = self.suggestions.nearest(event.y)
        if self.suggestions.bbox(index):
            self.suggestions.selection_clear(0, tk.END)
            self.suggestions.selection_set(index)
            self.use()

    def use(self):
        selected = self.suggestions.curselection() if self.suggestions.winfo_manager() else ()
        value = self.suggestions.get(selected[0]) if selected else self.query.get()
        if value.strip() and self.select(value):
            self.reset()
        self.entry.focus_set()

    def reset(self):
        self.query.set("")
        self.close()


def color_dialog(parent, title, tag, initial="", creating=False):
    window = modal(parent, title)
    body = ttk.Frame(window, padding=18)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text=tag, wraplength=335, font=("Segoe UI", 13, "bold")).pack(anchor="w")
    color = tk.StringVar(window, initial)
    sample = tk.Label(body, text="  ", background=initial or SURFACE, highlightbackground=LINE, highlightthickness=1)
    sample.pack(anchor="w", pady=(10, 0))

    def set_color(value):
        color.set(value)
        sample.configure(background=value or SURFACE)

    def pick():
        _, value = colorchooser.askcolor(color.get() or ACCENT, parent=window, title="Choose tag color")
        if value:
            set_color(value)

    actions = ttk.Frame(body)
    actions.pack(fill="x", pady=(10, 0))
    ttk.Button(actions, text="Choose color", command=pick).pack(side="left")
    ttk.Button(actions, text="Clear color", command=lambda: set_color("")).pack(side="left", padx=5)
    result = []

    def accept():
        result.append(color.get())
        window.destroy()

    controls = ttk.Frame(body)
    controls.pack(fill="x", pady=(14, 0))
    ttk.Button(controls, text="Cancel", command=window.destroy).pack(side="right")
    done = ttk.Button(controls, text="Create tag" if creating else "Save color", style="Primary.TButton", command=accept)
    done.pack(side="right", padx=5)
    window.bind("<Escape>", lambda _: window.destroy())
    window.bind("<Return>", activate_focused)
    window.bind("<Control-Return>", lambda _: accept())
    center(window, parent, 380, 215)
    done.focus_set()
    parent.wait_window(window)
    if parent.winfo_exists():
        parent.grab_set()
    return result[0] if result else None


class TagEditor(ttk.Frame):
    def __init__(self, parent, catalog, changed, remember=False):
        super().__init__(parent, style="Panel.TFrame")
        self.catalog = catalog
        self.changed = changed
        self.remember = remember
        self.main = ""
        self.additional = []
        self.draft_colors = {}
        self.checked = {}
        ttk.Label(self, text="Main tag", style="Panel.TLabel").pack(anchor="w")
        self.main_picker = TagPicker(self, self.names, lambda text: self.add(text, main=True))
        self.main_picker.pack(fill="x", pady=(4, 0))
        self.main_chip = ttk.Frame(self, style="Panel.TFrame")
        self.main_chip.pack(fill="x", pady=(3, 7))
        ttk.Label(self, text="Additional tags", style="Panel.TLabel").pack(anchor="w")
        self.extra_picker = TagPicker(self, self.names, lambda text: self.add(text, main=False))
        self.extra_picker.pack(fill="x", pady=(4, 0))
        viewport = ttk.Frame(self, style="Panel.TFrame")
        viewport.pack(fill="x", pady=(3, 0))
        canvas = tk.Canvas(viewport, height=92, background=SURFACE, highlightthickness=0)
        scroll = ttk.Scrollbar(viewport, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="x", expand=True)
        self.extra_chips = ttk.Frame(canvas, style="Panel.TFrame")
        item = canvas.create_window((0, 0), window=self.extra_chips, anchor="nw")
        canvas.bind("<Configure>", lambda event: canvas.itemconfigure(item, width=event.width))
        self.extra_chips.bind("<Configure>", lambda _: canvas.configure(scrollregion=canvas.bbox("all")))
        self.canvas = canvas

    def show_focused(self, canvas, widget):
        row = widget.master
        canvas.update_idletasks()
        height = self.extra_chips.winfo_height()
        if height > canvas.winfo_height():
            position = row.winfo_y() / height
            lower, upper = canvas.yview()
            if position < lower or (row.winfo_y() + row.winfo_height()) / height > upper:
                canvas.yview_moveto(position)

    def names(self):
        return self.catalog.colors.keys() | self.draft_colors.keys()

    def add(self, raw, main):
        parent = self.winfo_toplevel()
        try:
            tag = self.catalog.canonical(raw)
        except ValueError as error:
            messagebox.showerror("Tag name", str(error), parent=parent)
            return False
        tag = next((name for name in self.draft_colors if name.casefold() == tag.casefold()), tag)
        if tag not in self.names():
            color = color_dialog(parent, "New tag", tag, creating=True)
            if color is None:
                return False
            self.draft_colors[tag] = color
        if main:
            if tag in self.additional:
                self.additional.remove(tag)
            self.main = tag
        elif tag != self.main and tag not in self.additional:
            self.additional.append(tag)
        self.render()
        return True

    def reset(self, defaults=Tags()):
        self.main, self.additional = defaults.main, list(defaults.additional)
        self.draft_colors.clear()
        self.checked.clear()
        for tag in (self.main, *self.additional):
            if tag and self.remember:
                self.checked[tag] = tk.BooleanVar(self, True)
        self.main_picker.reset()
        self.extra_picker.reset()
        self.render()

    def close_suggestions(self):
        first = self.main_picker.close()
        second = self.extra_picker.close()
        return first or second

    def selection(self):
        main = self.catalog.canonical(self.main) if self.main else ""
        extra = tuple(dict.fromkeys(self.catalog.canonical(tag) for tag in self.additional))
        extra = tuple(tag for tag in extra if tag != main)
        checked = {self.catalog.canonical(tag) for tag, state in self.checked.items() if state.get()}
        colors = {
            tag: self.draft_colors[tag] for tag in (main, *extra)
            if tag in self.draft_colors and tag not in self.catalog.colors
        }
        return Tags(main, extra), Tags(main if main in checked else "", tuple(tag for tag in extra if tag in checked)), colors

    def remove(self, tag, main):
        if main:
            self.main = ""
        else:
            self.additional.remove(tag)
        self.checked.pop(tag, None)
        self.render()
        (self.main_picker if main else self.extra_picker).entry.focus_set()

    def render(self):
        for frame in (self.main_chip, self.extra_chips):
            for child in frame.winfo_children():
                child.destroy()
        if self.main:
            self.chip(self.main_chip, self.main, main=True)
        for tag in self.additional:
            self.chip(self.extra_chips, tag, main=False)
        self.changed()

    def chip(self, parent, tag, main):
        row = ttk.Frame(parent, style="Panel.TFrame")
        row.pack(fill="x", pady=1)
        color = self.catalog.colors.get(tag, self.draft_colors.get(tag, "")) or "#E5EEFF"
        rgb = [int(color[i:i + 2], 16) for i in (1, 3, 5)]
        foreground = INK if sum(c * w for c, w in zip(rgb, (.299, .587, .114))) >= 150 else SURFACE
        tk.Label(row, text=tag, background=color, foreground=foreground, padx=7, pady=3,
                 wraplength=190, justify="left").pack(side="left")
        remove = ttk.Button(row, text="Remove", command=lambda: self.remove(tag, main))
        remove.pack(side="right")
        if not main:
            remove.bind("<FocusIn>", lambda event: self.show_focused(self.canvas, event.widget))
        if self.remember:
            if tag not in self.checked:
                self.checked[tag] = tk.BooleanVar(self, False)
            check = ttk.Checkbutton(row, text="Remember for this description", style="Panel.TCheckbutton",
                                    variable=self.checked[tag])
            check.pack(side="right", padx=4)
            if not main:
                check.bind("<FocusIn>", lambda event: self.show_focused(self.canvas, event.widget))


def activate_focused(event):
    if isinstance(event.widget, ttk.Button):
        event.widget.invoke()
        return "break"


class ProcessingWindow:
    def __init__(self, parent, store, session, original, complete):
        self.store = store
        self.session = session
        self.original = original
        self.complete = complete
        self.window = window = modal(parent, "Review statement")
        self.split_open = False
        self.split_description = tk.StringVar(window)
        container = ttk.Frame(window, padding=16)
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=1, uniform="panels")
        container.columnconfigure(1, weight=0)
        container.rowconfigure(0, weight=1)
        self.main_panel = main = ttk.Frame(container, style="Panel.TFrame", padding=16)
        main.grid(row=0, column=0, sticky="nsew")
        self.split_panel = split = ttk.Frame(container, style="Panel.TFrame", padding=16)

        self.progress_text = ttk.Label(main, style="PanelMuted.TLabel")
        self.progress_text.pack(anchor="w")
        self.progress = ttk.Progressbar(main, maximum=session.total)
        self.progress.pack(fill="x", pady=(6, 12))
        self.description = ttk.Label(main, style="Heading.TLabel", wraplength=440)
        self.description.pack(anchor="w")
        self.metadata = ttk.Label(main, style="PanelMuted.TLabel")
        self.metadata.pack(anchor="w", pady=(4, 0))
        self.amount = ttk.Label(main, style="Amount.TLabel")
        self.amount.pack(anchor="w", pady=(2, 8))
        self.editor = TagEditor(main, session.catalog, self.update_buttons, remember=True)
        self.notice = ttk.Label(main, style="PanelMuted.TLabel", wraplength=430)

        self.footer = ttk.Frame(main, style="Panel.TFrame")
        self.footer.pack(side="bottom", fill="x")
        self.stash_button = ttk.Button(self.footer, command=self.toggle_stash)
        self.stash_button.pack(anchor="w", pady=(0, 7))
        secondary = ttk.Frame(self.footer, style="Panel.TFrame")
        secondary.pack(fill="x", pady=(0, 5))
        primary = ttk.Frame(self.footer, style="Panel.TFrame")
        primary.pack(fill="x")
        ttk.Button(primary, text="Cancel import", command=self.cancel).pack(side="left")
        self.drop_button = ttk.Button(secondary, text="Drop transaction", command=self.drop)
        self.drop_button.pack(side="left")
        self.split_button = ttk.Button(secondary, command=self.add_to_split)
        self.split_button.pack(side="left", padx=5)
        self.save_button = ttk.Button(primary, text="Save and continue", style="Primary.TButton", command=self.save_current)
        self.save_button.pack(side="right")
        self.finish_button = ttk.Button(primary, text="Finish import", style="Primary.TButton", command=self.finish)

        split_header = ttk.Frame(split, style="Panel.TFrame")
        split_header.pack(fill="x")
        ttk.Label(split_header, text="Split stash", style="Heading.TLabel").pack(side="left")
        ttk.Button(split_header, text="Collapse", command=self.toggle_stash).pack(side="right")
        self.net = ttk.Label(split, style="Amount.TLabel")
        self.net.pack(anchor="w", pady=(4, 6))
        list_frame = ttk.Frame(split, style="Panel.TFrame")
        list_frame.pack(fill="x")
        self.stash_list = ttk.Treeview(list_frame, columns=("amount",), show="tree headings", height=4, selectmode="browse")
        self.stash_list.heading("#0", text="Transaction")
        self.stash_list.heading("amount", text="Amount")
        self.stash_list.column("#0", width=215, minwidth=80)
        self.stash_list.column("amount", width=110, minwidth=85, anchor="e", stretch=False)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.stash_list.yview)
        self.stash_list.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.stash_list.pack(side="left", fill="x", expand=True)
        ttk.Button(split, text="Return selected to queue", command=self.remove_from_split).pack(anchor="w", pady=(4, 8))
        ttk.Label(split, text="Split description", style="Panel.TLabel").pack(anchor="w")
        ttk.Entry(split, textvariable=self.split_description).pack(fill="x", pady=(3, 8))
        self.split_editor = TagEditor(split, session.catalog, self.update_buttons)
        self.split_editor.pack(fill="x")
        split_footer = ttk.Frame(split, style="Panel.TFrame")
        split_footer.pack(side="bottom", fill="x")
        ttk.Button(split_footer, text="Cancel split", command=self.cancel_split).pack(side="left")
        self.finish_split_button = ttk.Button(split_footer, text="Finish split", style="Primary.TButton", command=self.finish_split)
        self.finish_split_button.pack(side="right")

        window.protocol("WM_DELETE_WINDOW", self.cancel)
        window.bind("<Escape>", self.escape)
        window.bind("<Return>", activate_focused)
        window.bind("<Control-Return>", self.primary_shortcut)
        window.bind("<Control-Shift-D>", lambda _: self.drop())
        window.bind("<Control-Shift-S>", lambda _: self.add_to_split())
        window.bind("<Control-Shift-V>", lambda _: self.toggle_stash())
        self.show_current()
        center(window, parent, 650, 710)
        self.focus_current()

    def update_buttons(self):
        item = self.session.current
        self.save_button.state(["!disabled"] if item and item.amount < 0 and self.editor.main else ["disabled"])
        self.finish_split_button.state(["!disabled"] if self.session.stash and self.split_editor.main else ["disabled"])
        self.finish_button.state(["disabled"] if self.session.stash else ["!disabled"])

    def show_current(self):
        session = self.session
        item = session.current
        left = len(session.pending)
        self.progress.configure(value=session.total - left)
        self.progress_text.configure(text=f"Transaction {session.total - left + 1} of {session.total}" if item
                                     else f"{session.total} transactions reviewed")
        self.editor.pack_forget()
        self.notice.pack_forget()
        self.editor.reset(session.defaults(item) if item else Tags())
        if item:
            self.finish_button.pack_forget()
            for button in (self.drop_button, self.split_button, self.save_button):
                button.pack_forget()
            self.drop_button.pack(side="left")
            self.split_button.pack(side="left", padx=5)
            self.split_button.configure(text="Add to split" if session.stash else "Split")
            self.description.configure(text=item.description)
            label = "Incoming" if item.amount > 0 else "Outgoing"
            self.metadata.configure(text=f"{item.when:%Y-%m-%d}  ·  {label}")
            self.amount.configure(text=money(item.amount, item.currency, signed=True))
            if item.amount < 0:
                self.editor.pack(fill="x", before=self.footer)
                self.save_button.pack(side="right")
            else:
                self.notice.configure(text="Drop this incoming transaction or use it to offset a payment in a split.")
                self.notice.pack(anchor="w", before=self.footer)
        else:
            for button in (self.drop_button, self.split_button, self.save_button):
                button.pack_forget()
            self.finish_button.pack(side="right")
            count = len(session.rows)
            self.description.configure(text="Finish the open split" if session.stash else "Ready to save")
            self.metadata.configure(text=f"{count} report rows  ·  {session.dropped} dropped")
            self.amount.configure(text="")
        if session.stash:
            self.stash_button.configure(text=f"Split stash ({len(session.stash)})")
            self.stash_button.pack(anchor="w", pady=(0, 7), before=self.footer.winfo_children()[1])
            self.update_stash()
        else:
            self.stash_button.pack_forget()
        self.update_buttons()

    def focus_current(self):
        if self.session.current:
            if self.session.current.amount < 0:
                (self.save_button if self.editor.main else self.editor.main_picker.entry).focus_set()
            else:
                self.drop_button.focus_set()
        elif self.session.stash:
            self.stash_button.focus_set()
        else:
            self.finish_button.focus_set()

    def update_stash(self):
        self.stash_list.delete(*self.stash_list.get_children())
        for i, item in enumerate(self.session.stash):
            self.stash_list.insert("", "end", iid=str(i), text=f"{item.when:%m-%d}  {item.description}",
                                   values=(money(item.amount, item.currency, signed=True),))
        if self.session.stash:
            net = money(self.session.net_spending, self.session.stash[0].currency)
            self.net.configure(text=f"Net spending  {net}")

    def show_stash(self, opened):
        if opened == self.split_open:
            return
        self.split_open = opened
        panel = self.split_panel.master
        if opened:
            panel.columnconfigure(1, weight=1, uniform="panels")
            self.split_panel.grid(row=0, column=1, sticky="nsew", padx=(12, 0))
        else:
            self.split_editor.close_suggestions()
            self.split_panel.grid_remove()
            panel.columnconfigure(1, weight=0, uniform="")
        width = min(1180 if opened else 650, self.window.winfo_screenwidth() - 32)
        x = min(self.window.winfo_x(), self.window.winfo_screenwidth() - width - 16)
        self.window.geometry(f"{width}x{self.window.winfo_height()}+{max(0, x)}+{self.window.winfo_y()}")

    def toggle_stash(self):
        if self.session.stash:
            self.show_stash(not self.split_open)
            if self.split_open:
                self.split_editor.main_picker.entry.focus_set()
            else:
                self.focus_current()

    def advance(self):
        self.show_current()
        self.show_stash(bool(self.session.stash and not self.session.current))
        self.focus_current()

    def save_current(self):
        if self.session.current and self.session.current.amount < 0 and self.editor.main:
            self.session.save_transaction(*self.editor.selection())
            self.advance()

    def drop(self):
        if self.session.current:
            self.session.drop()
            self.advance()

    def add_to_split(self):
        item = self.session.current
        if not item:
            return
        first = not self.session.stash
        try:
            self.session.add_to_split()
        except ValueError as error:
            messagebox.showinfo("Split stash", str(error), parent=self.window)
            return
        if first:
            self.split_description.set(item.description)
        self.show_current()
        self.show_stash(first or not self.session.current)
        self.focus_current()

    def remove_from_split(self):
        selected = self.stash_list.selection()
        if selected:
            index = int(selected[0])
            self.session.remove_from_split(index)
            if self.session.stash and index == 0:
                self.split_description.set(self.session.stash[0].description)
            if not self.session.stash:
                self.split_editor.reset()
            self.show_stash(bool(self.session.stash))
            self.show_current()
            self.focus_current()

    def cancel_split(self):
        self.session.cancel_split()
        self.split_editor.reset()
        self.advance()

    def finish_split(self):
        if self.session.stash and self.split_editor.main:
            tags, _, colors = self.split_editor.selection()
            self.session.finish_split(self.split_description.get(), tags, colors)
            self.split_editor.reset()
            # Finishing the stash leaves the current transaction's draft intact.
            self.show_stash(False)
            if self.session.current:
                self.stash_button.pack_forget()
                self.split_button.configure(text="Split")
            else:
                self.show_current()
            self.focus_current()

    def primary_shortcut(self, _):
        focus = self.window.focus_get()
        if self.split_open and focus and str(focus).startswith(str(self.split_panel) + "."):
            self.finish_split()
        elif self.session.current:
            self.save_current()
        else:
            self.finish()
        return "break"

    def escape(self, _):
        left = self.editor.close_suggestions()
        right = self.split_editor.close_suggestions()
        if not (left or right):
            self.cancel()
        return "break"

    def finish(self):
        if self.session.current or self.session.stash:
            return
        try:
            self.store.save(
                self.session.rows, self.original, self.session.catalog, vendor_changes=self.session.vendor_changes,
            )
        except FILE_ERRORS as error:
            file_error(self.window, error)
            return
        self.window.destroy()
        self.complete(self.session)

    def cancel(self):
        if messagebox.askyesno("Cancel import?", "Discard the current import’s unsaved decisions?", parent=self.window):
            self.window.destroy()


class ManageWindow:
    def __init__(self, parent, store, year):
        self.store = store
        self.year = year
        self.catalog = store.catalog_for(year)
        self.window = window = modal(parent, f"Manage vendor tags · {year}")
        panel = ttk.Frame(window, style="Panel.TFrame", padding=20)
        panel.pack(fill="both", expand=True, padx=14, pady=14)
        ttk.Label(panel, text=f"Vendor tags · {year}", style="Heading.TLabel").pack(anchor="w")
        notebook = ttk.Notebook(panel)
        notebook.pack(fill="both", expand=True, pady=(12, 10))
        colors = ttk.Frame(notebook, style="Panel.TFrame", padding=12)
        vendors = ttk.Frame(notebook, style="Panel.TFrame", padding=12)
        notebook.add(vendors, text="Vendor defaults")
        notebook.add(colors, text="Tag colors")
        notebook.enable_traversal()
        self.tag = ttk.Combobox(colors, state="readonly")
        self.tag.pack(fill="x")
        self.tag.bind("<<ComboboxSelected>>", lambda _: self.show_color())
        self.color_status = ttk.Label(colors, style="PanelMuted.TLabel")
        self.color_status.pack(anchor="w", pady=8)
        self.color_button = ttk.Button(colors, text="Edit color", command=self.edit_color)
        self.color_button.pack(anchor="w")
        self.vendor = ttk.Combobox(vendors, state="readonly")
        self.vendor.pack(fill="x")
        self.vendor.bind("<<ComboboxSelected>>", lambda _: self.show_vendor())
        self.editor = TagEditor(vendors, self.catalog, lambda: None)
        self.editor.pack(fill="x", pady=10)
        self.save_vendor_button = ttk.Button(vendors, text="Save vendor defaults", style="Primary.TButton",
                                             command=self.save_vendor)
        self.save_vendor_button.pack(anchor="e")
        self.status = ttk.Label(panel, style="PanelMuted.TLabel")
        self.status.pack(side="left")
        ttk.Button(panel, text="Close", command=window.destroy).pack(side="right")
        window.bind("<Escape>", self.escape)
        window.bind("<Return>", activate_focused)
        self.refresh()
        center(window, parent, 655, 595)
        self.vendor.focus_set()

    def refresh(self):
        self.vendor_keys = sorted(self.catalog.vendors, key=lambda key: self.catalog.vendors[key][0].casefold())
        self.vendor.configure(values=[self.catalog.vendors[key][0] for key in self.vendor_keys])
        if self.vendor.current() < 0 and self.vendor_keys:
            self.vendor.current(0)
        self.tag.configure(values=sorted(self.catalog.colors, key=str.casefold))
        if self.tag.current() < 0 and self.catalog.colors:
            self.tag.current(0)
        self.show_vendor()
        self.show_color()

    def show_vendor(self):
        index = self.vendor.current()
        self.editor.pack_forget()
        self.save_vendor_button.pack_forget()
        if index < 0:
            self.vendor.set("No remembered descriptions")
            return
        self.editor.reset(self.catalog.vendors[self.vendor_keys[index]][1])
        self.editor.pack(fill="x", pady=10)
        self.save_vendor_button.pack(anchor="e")

    def show_color(self):
        tag = self.tag.get()
        color = self.catalog.colors.get(tag)
        self.color_status.configure(text=color or ("Default color" if tag else "No tags yet"))
        self.color_button.state(["!disabled"] if tag else ["disabled"])

    def edit_color(self):
        tag = self.tag.get()
        color = color_dialog(self.window, "Edit tag color", tag, self.catalog.colors[tag])
        if color is not None:
            updated = self.catalog.copy()
            updated.colors[tag] = color
            self.save(updated)

    def save_vendor(self):
        key = self.vendor_keys[self.vendor.current()]
        tags, _, colors = self.editor.selection()
        updated = self.catalog.copy()
        updated.colors.update(colors)
        if tags.main or tags.additional:
            updated.vendors[key] = (updated.vendors[key][0], tags)
        else:
            del updated.vendors[key]
        self.save(updated)

    def save(self, updated):
        try:
            self.store.save([], self.catalog, updated, catalog_year=self.year)
        except FILE_ERRORS as error:
            file_error(self.window, error)
            return
        self.catalog = self.editor.catalog = updated
        self.refresh()
        self.status.configure(text="Changes saved")

    def escape(self, _):
        if not self.editor.close_suggestions():
            self.window.destroy()
        return "break"


class App:
    def __init__(self, root):
        self.root = root
        self.folder = Path.cwd()
        self.statement = None
        root.title("Revolut Monthly Spending")
        root.geometry("650x400")
        root.minsize(510, 365)
        root.configure(background=BACKGROUND)
        configure_style(root)
        body = ttk.Frame(root, padding=24)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Revolut Monthly Spending", style="Title.TLabel").pack(anchor="w")
        input_panel = ttk.Frame(body, style="Panel.TFrame", padding=15)
        input_panel.pack(fill="x", pady=(14, 12))
        ttk.Label(input_panel, text="Revolut statement", style="Panel.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(input_panel, text="Report folder", style="Panel.TLabel").grid(row=2, column=0, sticky="w", pady=(10, 0))
        self.statement_label = ttk.Label(input_panel, text="Choose a Revolut Excel export", style="PanelMuted.TLabel", wraplength=380)
        self.statement_label.grid(row=1, column=0, sticky="w")
        self.folder_label = ttk.Label(input_panel, text=str(self.folder), style="PanelMuted.TLabel", wraplength=380)
        self.folder_label.grid(row=3, column=0, sticky="w")
        input_panel.columnconfigure(0, weight=1)
        ttk.Button(input_panel, text="Choose statement", command=self.pick_statement).grid(row=0, column=1, rowspan=2, sticky="e")
        ttk.Button(input_panel, text="Choose folder", command=self.pick_folder).grid(row=2, column=1, rowspan=2, sticky="e", pady=(10, 0))
        controls = ttk.Frame(body)
        controls.pack(fill="x")
        ttk.Button(controls, text="Manage vendor tags", command=self.manage).pack(side="left")
        self.begin = ttk.Button(controls, text="Review transactions", style="Primary.TButton", command=self.start)
        self.begin.pack(side="right")
        self.begin.state(["disabled"])
        self.status = ttk.Label(body, style="Muted.TLabel", wraplength=550)
        self.status.pack(anchor="w", pady=(14, 0))
        root.bind("<Control-o>", lambda _: self.pick_statement())
        root.bind("<Return>", activate_focused)

    def pick_statement(self):
        path = filedialog.askopenfilename(
            parent=self.root, title="Select a Revolut statement", filetypes=[("Excel statement", "*.xlsx")],
        )
        if path:
            self.statement = Path(path)
            self.statement_label.configure(text=self.statement.name)
            self.status.configure(text="")
            self.begin.state(["!disabled"])
            self.begin.focus_set()

    def pick_folder(self):
        path = filedialog.askdirectory(parent=self.root, title="Select the report folder", initialdir=self.folder)
        if path:
            self.folder = Path(path)
            self.folder_label.configure(text=str(self.folder))
            self.status.configure(text="")

    def start(self):
        if not self.statement:
            return
        try:
            transactions = read_statement(self.statement)
            store = ReportStore(self.folder)
        except FILE_ERRORS as error:
            file_error(self.root, error)
            return
        pending = [item for item in transactions if item.key not in store.source_keys]
        skipped = len(transactions) - len(pending)
        if not pending:
            self.status.configure(text=f"No new transactions. {skipped} already saved.")
            return
        original = Catalog()
        for year in sorted({item.when.year for item in pending}):
            original.colors.update(store.catalog_for(year).colors)
        session = ImportSession(pending, original.copy(), store.catalogs)

        def complete(result):
            self.status.configure(text=f"{len(result.rows)} report rows saved · {result.dropped} dropped · {skipped} already saved")

        ProcessingWindow(self.root, store, session, original, complete)

    def manage(self):
        try:
            store = ReportStore(self.folder)
        except FILE_ERRORS as error:
            file_error(self.root, error)
            return
        years = sorted(store.catalogs, reverse=True)
        if not years:
            self.status.configure(text="Import a statement to create the first tag list.")
            return
        if len(years) == 1:
            ManageWindow(self.root, store, years[0])
            return
        window = modal(self.root, "Choose a workbook")
        panel = ttk.Frame(window, padding=16)
        panel.pack(fill="both", expand=True)
        ttk.Label(panel, text="Report year").pack(anchor="w")
        year = ttk.Combobox(panel, values=years, state="readonly")
        year.current(0)
        year.pack(fill="x", pady=(4, 10))

        def open_workbook():
            selected = int(year.get())
            window.destroy()
            ManageWindow(self.root, store, selected)

        ttk.Button(panel, text="Open", style="Primary.TButton", command=open_workbook).pack(side="right")
        window.bind("<Escape>", lambda _: window.destroy())
        window.bind("<Return>", lambda _: open_workbook())
        center(window, self.root, 305, 150)
        year.focus_set()


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
