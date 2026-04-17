import customtkinter as ctk
from tkinter import messagebox, StringVar, END
from docxtpl import DocxTemplate
from docx.opc.exceptions import PackageNotFoundError
from num2words import num2words as nw
import os
import sys
import re
from datetime import datetime
from tkcalendar import DateEntry as _DateEntry
from tkinter import ttk
from dateutil.relativedelta import relativedelta
from functools import partial
import calendar

# ─────────────────────────────────────────────
#  THEME & STYLE CONSTANTS
# ─────────────────────────────────────────────
DARK_BG       = "#0f1923"
PANEL_BG      = "#162030"
CARD_BG       = "#1c2d3f"
ACCENT        = "#00c896"
ACCENT_HOVER  = "#00a87e"
TEXT_PRIMARY  = "#e8f4f0"
TEXT_SECONDARY= "#7fb3a0"
BORDER_COLOR  = "#2a4a5e"
ERROR_COLOR   = "#e05c5c"
SUCCESS_COLOR = "#00c896"
WARNING_COLOR = "#f0a500"

TITLE_FONT  = ("Georgia", 28, "bold")
LABEL_FONT  = ("Georgia", 13)
ENTRY_FONT  = ("Courier New", 13)
BTN_FONT    = ("Georgia", 13, "bold")
HEADER_FONT = ("Georgia", 15, "bold")
NAV_FONT    = ("Georgia", 12, "bold")

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("dark-blue")


# ─────────────────────────────────────────────
#  UTILITY HELPERS
# ─────────────────────────────────────────────

def correction_linguistique(value):
    value = value.strip()

    voyelles = ("a", "e", "i", "o", "u", "h", "A", "E", "I", "O", "U", "H")

    # on ajoute "d'" si le mot commence par voyelle
    if value.startswith(voyelles):
        return f"d'{value}"

    return f"de {value}"

def get_month_in_letter(list_month_number):
    list_month_per_year = list_month_number.split("+")

    dict_month = {
        "01": "Janvier",
        "02": "Février",
        "03": "Mars",
        "04": "Avril",
        "05": "Mai",
        "06": "Juin",
        "07": "Juillet",
        "08": "Août",
        "09": "Septembre",
        "10": "Octobre",
        "11": "Novembre",
        "12": "Décembre"
    }

    result = []

    for item in list_month_per_year:
        months_part, year = item.split("/")

        if len(year) != 4 or not year.isdigit():
            raise ValueError("Année invalide (4 chiffres requis).")

        months = months_part.split(",")

        months_letters = []

        for month in months:
            month = month.strip().zfill(2)

            if month not in dict_month:
                raise ValueError("Mois invalide (1 à 12).")

            months_letters.append(dict_month[month])

        result.append(", ".join(months_letters) + f" /{year}")

    return ", ".join(result)

def validate_date(date_str):
    """Accepts dd/mm/yyyy or dd-mm-yyyy."""
    date_str = date_str.strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y"):
        try:
            datetime.strptime(date_str, fmt)
            return True
        except ValueError:
            pass
    return False

def validate_number(value):
    try:
        return int(value) > 0
    except (ValueError, TypeError):
        return False

def safe_int(value, field_name):
    """Returns int or raises ValueError with friendly message."""
    try:
        v = int(str(value).strip())
        if v <= 0:
            raise ValueError(f"'{field_name}' doit être un nombre positif.")
        return v
    except ValueError:
        raise ValueError(f"'{field_name}' doit être un nombre entier valide.")

def get_template_path(filename):
    if getattr(sys, 'frozen', False):
        # Mode exe : PyInstaller extrait les fichiers dans _MEIPASS
        base_dir = sys._MEIPASS
    else:
        # Mode script normal
        base_dir = os.path.dirname(os.path.realpath(__file__))
    return os.path.join(base_dir,"documents_references", filename)

def save_document(doc, prenom, nom, prefix, type_doc):
    # Chemin du Bureau de l'utilisateur courant
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    
    # Dossier "Contrat" sur le Bureau
    document_dir = os.path.join(desktop, "Documents générés")
    
    # Créer le dossier s'il n'existe pas
    if not os.path.exists(document_dir):
        os.makedirs(document_dir)
    
    if(type_doc == "HO"):
        type_doc_dir = os.path.join(document_dir, "Contrats habitations")
    elif(type_doc == "CO"):
        type_doc_dir = os.path.join(document_dir, "Contrats commercials")
    elif(type_doc == "HA"):
        type_doc_dir = os.path.join(document_dir, "Contrats habitations anonymes")
    elif(type_doc == "CA"):
        type_doc_dir = os.path.join(document_dir, "Contrats commercials anonymes")
    elif(type_doc == "MED"):
        type_doc_dir = os.path.join(document_dir, "Mises en demeure")
    elif(type_doc == "PO"):
        type_doc_dir = os.path.join(document_dir, "Procurations")
    elif(type_doc == "MG"):
        type_doc_dir = os.path.join(document_dir, "Mandats gerances")
    elif(type_doc == "RD"):
        type_doc_dir = os.path.join(document_dir, "Reconnaissance dette")
    else:
        show_error("Type document inexistant")

    if not os.path.exists(type_doc_dir):
        os.makedirs(type_doc_dir)
    
    # Date et heure actuelle
    now = datetime.now()
    date_str = now.strftime("%Y-%m-%d_%H-%M-%S")  # format: 2026-03-30_14-25-10
    
    # Chemin complet du fichier avec date et heure
    output_file = os.path.join(type_doc_dir, f"{prefix}_{prenom}_{nom}_{date_str}.docx")
    
    # Sauvegarder le document
    doc.save(output_file)

    # Ouvrir le document
    os.startfile(output_file)
    
    return output_file

def set_first_letter_uppercase(chaine):
    chaine = chaine.lower()
    mots = chaine.split()
    mots_maj = [mot.capitalize() for mot in mots]
    return " ".join(mots_maj)

# ─────────────────────────────────────────────
#  REUSABLE WIDGET FACTORY
# ─────────────────────────────────────────────
def make_label(parent, text, row, col, padx=10, pady=(12, 2), sticky="w", columnspan=1):
    lbl = ctk.CTkLabel(parent, text=text, font=LABEL_FONT,
                       text_color=TEXT_SECONDARY, anchor="w")
    lbl.grid(row=row, column=col, padx=padx, pady=pady,
             sticky=sticky, columnspan=columnspan)
    return lbl

def make_entry(parent, textvariable, row, col, width=220, padx=10, pady=(0, 8), columnspan=1, placeholder=""):
    ent = ctk.CTkEntry(parent, textvariable=textvariable, width=width,
                       font=ENTRY_FONT, fg_color=CARD_BG,
                       text_color=TEXT_PRIMARY, border_color=BORDER_COLOR,
                       border_width=1, corner_radius=8,
                       placeholder_text=placeholder,
                       placeholder_text_color=TEXT_SECONDARY)
    ent.grid(row=row, column=col, padx=padx, pady=pady,
             sticky="ew", columnspan=columnspan)
    return ent

def make_combo(parent, variable, values, row, col, width=220, padx=10, pady=(0, 8)):
    combo = ctk.CTkComboBox(parent, variable=variable, values=values,
                            width=width, font=ENTRY_FONT,
                            fg_color=CARD_BG, text_color=TEXT_PRIMARY,
                            border_color=BORDER_COLOR, border_width=1,
                            button_color=ACCENT, button_hover_color=ACCENT_HOVER,
                            dropdown_fg_color=PANEL_BG,
                            dropdown_text_color=TEXT_PRIMARY,
                            dropdown_hover_color=CARD_BG,
                            corner_radius=8, state="readonly")
    combo.grid(row=row, column=col, padx=padx, pady=pady, sticky="ew")
    return combo

def make_textbox(parent, row, col, width=220, height=70, padx=10, pady=(0, 8), columnspan=1):
    tb = ctk.CTkTextbox(parent, width=width, height=height,
                        font=ENTRY_FONT, fg_color=CARD_BG,
                        text_color=TEXT_PRIMARY, border_color=BORDER_COLOR,
                        border_width=1, corner_radius=8,
                        scrollbar_button_color=ACCENT)
    tb.grid(row=row, column=col, padx=padx, pady=pady,
            sticky="ew", columnspan=columnspan)
    return tb

def make_section_header(parent, text, row, col, columnspan=4):
    frm = ctk.CTkFrame(parent, fg_color=ACCENT, corner_radius=6, height=2)
    frm.grid(row=row, column=col, columnspan=columnspan,
             padx=10, pady=(18, 4), sticky="ew")
    lbl = ctk.CTkLabel(parent, text=f"  {text}", font=HEADER_FONT,
                       text_color=ACCENT, anchor="w")
    lbl.grid(row=row+1, column=col, columnspan=columnspan,
             padx=10, pady=(0, 6), sticky="w")
    return row + 2   # returns next available row

def make_date_range(parent, row, col=0, columnspan=4, padx=10, pady=(0,8)):
    """
    Retourne un dict avec les 3 StringVar : date_debut, duree, date_fin
    Le calcul se met à jour automatiquement dès que date_debut ou duree change.
    """
    vars = {
        "date_debut": StringVar(),
        "duree":      StringVar(),
        "date_fin":   StringVar(),
        "unite":      StringVar(value="annee"),
    }

    container = ctk.CTkFrame(parent, fg_color="transparent")
    container.grid(row=row, column=col, columnspan=columnspan,
                   padx=padx, pady=pady, sticky="ew")
    container.columnconfigure((0,1,2), weight=1)

    # ── Labels ───────────────────────────────
    ctk.CTkLabel(container, text="Date de départ", font=LABEL_FONT,
                 text_color=TEXT_SECONDARY).grid(row=0, column=0, sticky="w", padx=6)
    ctk.CTkLabel(container, text="Durée", font=LABEL_FONT,
                 text_color=TEXT_SECONDARY).grid(row=0, column=1, sticky="w", padx=6)
    ctk.CTkLabel(container, text="Date de fin  (auto)", font=LABEL_FONT,
                 text_color=ACCENT).grid(row=0, column=2, sticky="w", padx=6)

    # ── Date début ───────────────────────────
    debut_picker = make_date_picker(container, vars["date_debut"], row=1, col=0)

    # ── Durée entry ──────────────────────────
    duree_entry = make_entry(container, vars["duree"], row=1, col=1,
                             placeholder="ex: 12")

    # ── Date fin (lecture seule) ──────────────
    fin_entry = ctk.CTkEntry(container, textvariable=vars["date_fin"],
                             font=ENTRY_FONT, fg_color=CARD_BG,
                             text_color=ACCENT, border_color=ACCENT,
                             border_width=1, corner_radius=8,
                             state="disabled")
    fin_entry.grid(row=1, column=2, padx=6, pady=(0,8), sticky="ew")

    # ── Boutons radio unité ───────────────────
    radio_frame = ctk.CTkFrame(container, fg_color="transparent")
    radio_frame.grid(row=2, column=1, padx=6, pady=(0,6), sticky="w")

    ctk.CTkRadioButton(radio_frame, text="Années", variable=vars["unite"],
                    value="annee", font=LABEL_FONT,
                    text_color=TEXT_PRIMARY,
                    fg_color=ACCENT, hover_color=ACCENT_HOVER,
                    command=lambda: _compute(vars)).pack(side="left", padx=(0,12))

    ctk.CTkRadioButton(radio_frame, text="Mois", variable=vars["unite"],
                       value="mois", font=LABEL_FONT,
                       text_color=TEXT_PRIMARY,
                       fg_color=ACCENT, hover_color=ACCENT_HOVER,
                       command=lambda: _compute(vars)).pack(side="left")


    # ── Calcul automatique ───────────────────
    def _compute(v=vars):
        try:
            debut = datetime.strptime(v["date_debut"].get().strip(), "%d/%m/%Y")
            duree = int(v["duree"].get().strip())
            if duree <= 0:
                raise ValueError
            if v["unite"].get() == "mois":
                fin = debut + relativedelta(months=duree)
            else:
                fin = debut + relativedelta(years=duree)
            v["date_fin"].set(fin.strftime("%d/%m/%Y"))
        except (ValueError, TypeError):
            v["date_fin"].set("")   # champ vide si données incomplètes/invalides

    vars["date_debut"].trace_add("write", lambda *_: _compute())
    vars["duree"].trace_add("write",      lambda *_: _compute())
    vars["unite"].trace_add("write",      lambda *_: _compute())

    return vars

class DateEntryUp(_DateEntry):
    """DateEntry dont le calendrier s'ouvre vers le haut."""
    def drop_down(self):
        super().drop_down()
        if self._top_cal is not None and self._top_cal.winfo_exists():
            # Position actuelle du widget
            x = self.winfo_rootx()
            y = self.winfo_rooty()
            cal_height = self._top_cal.winfo_reqheight()
            # Place le calendrier au-dessus du widget
            self._top_cal.geometry(f"+{x}+{y - cal_height - 5}")

def make_date_picker(parent, textvariable, row, col, width=220, padx=10, pady=(0, 8)):
    # Style ttk pour coller au thème sombre
    style = ttk.Style()
    style.theme_use("clam")
    style.configure(
        "Custom.DateEntry",
        fieldbackground=CARD_BG,
        background=CARD_BG,
        foreground=TEXT_PRIMARY,
        arrowcolor=ACCENT,
        bordercolor=CARD_BG,
        lightcolor=CARD_BG,
        darkcolor=CARD_BG,
        insertcolor=TEXT_PRIMARY,
        font=ENTRY_FONT,
        relief="flat",
    )

    make_entry(parent, textvariable, row, col, padx=padx, pady=pady, placeholder="ex: Fatou")

    # wrapper = ctk.CTkFrame(parent, fg_color=CARD_BG,
    #                        corner_radius=8, width=width,
    #                        border_width=1, border_color=BORDER_COLOR)
    # wrapper.grid(row=row, column=col, padx=padx, pady=pady, sticky="ew")
    # wrapper.grid_propagate(False)

    picker =  DateEntryUp(
        parent,
        textvariable=textvariable,
        date_pattern="dd/mm/yyyy",
        style="Custom.DateEntry",
        # Calendrier déroulant
        background=PANEL_BG,
        foreground=TEXT_PRIMARY,
        selectbackground=ACCENT,
        selectforeground=DARK_BG,
        normalbackground=CARD_BG,
        normalforeground=TEXT_PRIMARY,
        weekendbackground=CARD_BG,
        weekendforeground=ACCENT,
        headersbackground=PANEL_BG,
        headersforeground=ACCENT,
        othermonthbackground=DARK_BG,
        othermonthforeground=BORDER_COLOR,
        othermonthwebackground=DARK_BG,
        othermonthweforeground=BORDER_COLOR,
        borderwidth=1,
        font=ENTRY_FONT,
        width=width // 10
    )
    picker.grid(row=row, column=col, padx=padx, pady=pady, sticky="ew", ipady=4)
    # picker.place(x=4, y=0, relwidth=1, relheight=1)
    return picker

def show_success(msg):
    messagebox.showinfo("Succès", msg)

def show_error(msg):
    messagebox.showerror("Erreur", msg)


# ─────────────────────────────────────────────
#  BASE FORM CLASS
# ─────────────────────────────────────────────
class BaseForm(ctk.CTkScrollableFrame):
    def __init__(self, master, **kwargs):
        super().__init__(master, fg_color=DARK_BG,
                         scrollbar_button_color=ACCENT,
                         scrollbar_button_hover_color=ACCENT_HOVER,
                         **kwargs)
        self.columnconfigure((0, 1, 2, 3), weight=1)

    def _btn_row(self, parent, row, on_validate, on_reset):
        btn_frame = ctk.CTkFrame(parent, fg_color="transparent")
        btn_frame.grid(row=row, column=0, columnspan=4,
                       padx=10, pady=24, sticky="ew")
        btn_frame.columnconfigure((0, 1, 2), weight=1)

        ctk.CTkButton(btn_frame, text="Valider", command=on_validate,
                      font=BTN_FONT, fg_color=ACCENT, hover_color=ACCENT_HOVER,
                      text_color=DARK_BG, corner_radius=10,
                      height=42).grid(row=0, column=0, padx=8, sticky="ew")

        ctk.CTkButton(btn_frame, text="Réinitialiser", command=on_reset,
                      font=BTN_FONT, fg_color=CARD_BG, hover_color=BORDER_COLOR,
                      text_color=TEXT_PRIMARY, corner_radius=10,
                      height=42, border_width=1,
                      border_color=BORDER_COLOR).grid(row=0, column=2, padx=8, sticky="ew")

# ─────────────────────────────────────────────
#  1. CONTRAT HABITATION
# ─────────────────────────────────────────────
class HabitationForm(BaseForm):
    def __init__(self, master, is_document_officiel=True):
        super().__init__(master)
        self.is_document_officiel = is_document_officiel
        self._build()

    def _build(self):
        r = 0
        # ── Bailleur ──────────────────────────────────
        r = make_section_header(self, "Informations Bailleur", r, 0)

        self.cv_bail = StringVar(value="M.")
        self.pr_bail = StringVar()
        self.no_bail = StringVar()

        make_label(self, "Civilité", r, 0)
        make_label(self, "Prénom", r, 1)
        make_label(self, "Nom", r, 2)
        r += 1
        make_combo(self, self.cv_bail, ["M.", "Mme"], r, 0)
        make_entry(self, self.pr_bail, r, 1, placeholder="ex: Mamadou")
        make_entry(self, self.no_bail, r, 2, placeholder="ex: Diallo")
        r += 1

        if(self.is_document_officiel == False):
            self.ty_pi_bail  = StringVar(value="CNI")
            self.nu_pi_bail  = StringVar()
            self.da_de_bail  = StringVar()

            make_label(self, "Type de pièce", r, 0)
            make_label(self, "N° pièce", r, 1)
            make_label(self, "Date délivrance", r, 2)
            r += 1
            make_combo(self, self.ty_pi_bail, ["CNI", "PASSEPORT"], r, 0)
            make_entry(self, self.nu_pi_bail, r, 1, placeholder="Numéro de la pièce")
            make_date_picker(self, self.da_de_bail, r, 2)
            r += 1

        # ── Locataire ─────────────────────────────────
        r = make_section_header(self, "Informations Locataire", r, 0)+1

        self.cv_loc = StringVar(value="M.")
        self.pr_loc = StringVar()
        self.no_loc = StringVar()
        self.ty_pi  = StringVar(value="CNI")
        self.nu_pi  = StringVar()
        self.da_de  = StringVar()

        make_label(self, "Civilité", r, 0)
        make_label(self, "Prénom", r, 1)
        make_label(self, "Nom", r, 2)
        r += 1
        make_combo(self, self.cv_loc, ["M.", "Mme"], r, 0)
        make_entry(self, self.pr_loc, r, 1, placeholder="ex: Fatou")
        make_entry(self, self.no_loc, r, 2, placeholder="ex: Ndiaye")
        r += 1

        make_label(self, "Type de pièce", r, 0)
        make_label(self, "N° pièce", r, 1)
        make_label(self, "Date délivrance", r, 2)
        r += 1
        make_combo(self, self.ty_pi, ["CNI", "PASSEPORT"], r, 0)
        make_entry(self, self.nu_pi, r, 1, placeholder="Numéro de la pièce")
        # make_entry(self, self.da_de, r, 2, placeholder="jj/mm/aaaa")
        make_date_picker(self, self.da_de, r, 2)
        r += 1

        # ── Contrat ───────────────────────────────────
        r = make_section_header(self, "Détails du Contrat", r, 0)

        self.mo_mm  = StringVar()
        self.mo_iav = StringVar()
        self.ni_lo = StringVar(value="rez-de-chaussée")
        self.du_co = StringVar()
        self.da_dbt  = StringVar()
        self.da_fin  = StringVar()
        self.da_ef  = StringVar()
        self.da_crt  = StringVar()

        make_label(self, "Montant mensuel (FCFA)", r, 0)
        make_label(self, "Mois d'avance", r, 1)
        make_label(self, "Niveau local", r, 2)
        
        r += 1
        make_entry(self, self.mo_mm,  r, 0, placeholder="ex: 75000")
        make_entry(self, self.mo_iav, r, 1, placeholder="ex: 3")
        make_combo(self, self.ni_lo, ["rez-de-chaussée", "1er étage", "2ème étage", "3ème étage", "4em étage"], r, 2)
        r += 1

        # make_label(self, "Date de début", r, 0)
        # make_label(self, "Durée du contrat", r, 1)
        # make_label(self, "Date de fin", r, 2)
        # r += 1
        # # make_entry(self, self.da_dbt,  r, 0, placeholder="jj/mm/aaaa")
        # make_date_picker(self, self.da_dbt, r, 0)
        # make_entry(self, self.du_co,  r, 1, placeholder="2")
        # make_date_picker(self, self.da_fin, r, 2)
        # make_entry(self, self.da_fin,  r, 2, placeholder="jj/mm/aaaa")
        r += 1
        make_label(self, "Date de création", r, 0)
        make_label(self, "Date d'effet", r, 2)
        r += 1
        # make_entry(self, self.da_crt,  r, 0, placeholder="jj/mm/aaaa")
        # make_entry(self, self.da_ef,  r, 2, placeholder="jj/mm/aaaa")
        make_date_picker(self, self.da_crt, r, 0)
        make_date_picker(self, self.da_ef, r, 2)
        r += 1

        make_label(self, "Adresse du bien", r, 0)
        make_label(self, "Description du local", r, 2)
        r += 1
        self.tb_adr = make_textbox(self, r, 0, height=80)
        self.tb_loc = make_textbox(self, r, 2, height=80)
        r += 1

        r = make_section_header(self, "Période du Contrat", r, 0)
        self.date_range = make_date_range(self, row=r)

        r += 1
        self._btn_row(self, r, self._create, self._reset)

    def _reset(self):
        for v in (self.cv_bail, self.cv_loc):
            v.set("M.")
        self.ty_pi.set("CNI")
        for v in (self.pr_bail, self.no_bail, self.pr_loc, self.no_loc,
                  self.nu_pi, self.da_de, self.mo_mm, self.mo_iav, self.da_ef, 
                  self.da_crt, self.da_dbt, self.da_fin, self.du_co, self.ni_lo ):
            v.set("")
        
        if(self.is_document_officiel == False):
            self.ty_pi_bail.set(""),
            self.nu_pi_bail.set(""),
            self.da_de_bail.set(""),
        
        self.tb_adr.delete("0.0", END)
        self.tb_loc.delete("0.0", END)

    def _create(self):
        errors = []
        if not self.pr_bail.get().strip(): errors.append("Prénom bailleur requis")
        if not self.no_bail.get().strip(): errors.append("Nom bailleur requis")
        if not self.pr_loc.get().strip():  errors.append("Prénom locataire requis")
        if not self.no_loc.get().strip():  errors.append("Nom locataire requis")
        if not self.nu_pi.get().strip():   errors.append("N° pièce locataire requis")
        if not self.tb_adr.get("0.0", END).strip(): errors.append("Adresse requise")
        if not self.tb_loc.get("0.0", END).strip(): errors.append("Local requis")
        if(self.is_document_officiel == False and not self.nu_pi_bail.get().strip()): errors.append("N° pièce bailleur requis")
        if not validate_date(self.da_de.get()):
            errors.append("Date délivrance invalide (jj/mm/aaaa)")
        if not validate_date(self.da_ef.get()):
            errors.append("Date d'effet invalide (jj/mm/aaaa)")

        try:
            montant_mensuel = safe_int(self.mo_mm.get(), "Montant mensuel")
            mois_avance     = safe_int(self.mo_iav.get(), "Mois d'avance")
            montant_avance  = montant_mensuel * mois_avance
        except ValueError as e:
            errors.append(str(e))
            montant_mensuel = mois_avance = montant_avance = 0

        if errors:
            show_error("\n".join(f"• {e}" for e in errors))
            return

        try:
            if(self.is_document_officiel == True):
                doc = DocxTemplate(get_template_path("Habitation_py.docx"))
            else:
                doc = DocxTemplate(get_template_path("Habitation_anonyme_py.docx"))
            context = {
                "civilite_bail": self.cv_bail.get(),
                "prenom_bail":   set_first_letter_uppercase(self.pr_bail.get().strip().title()),
                "nom_bail":      set_first_letter_uppercase(self.no_bail.get().strip().upper()),
                "civilite_loc":  self.cv_loc.get(),
                "prenom_loc":    set_first_letter_uppercase(self.pr_loc.get().strip().title()),
                "nom_loc":       set_first_letter_uppercase(self.no_loc.get().strip().upper()),
                "type_piece":    "de la CNI" if self.ty_pi.get() == "CNI" else "du PSPT",
                "num_piece":     self.nu_pi.get().strip(),
                "date_delivrance": self.da_de.get().strip(),
                "niveau_local": self.ni_lo.get(),
                "montant_mensuel": f"{montant_mensuel:,}".replace(",", " "),
                "montant_avance":  f"{montant_avance:,}".replace(",", " "),
                "montant_mensuel_lettre": nw(montant_mensuel, lang="fr"),
                "montant_avance_lettre":  nw(montant_avance, lang="fr"),
                "mois_avance":       str(mois_avance).zfill(2),
                "mois_avance_lettre": nw(mois_avance, lang="fr"),
                "duree_contrat": str(self.date_range["duree"].get()).zfill(2),
                "duree_contrat_lettre": nw(self.date_range["duree"].get(), lang="fr"),
                "date_debut": self.date_range["date_debut"].get(),
                "date_fin": self.date_range["date_fin"].get(),
                "unite": "ans" if self.date_range["unite"].get() == "annee" else "mois",
                "date_effet": self.da_ef.get().strip(),
                "date_creation": self.da_crt.get().strip(),
                "adresse": self.tb_adr.get("0.0", END).strip(),
                "local":   self.tb_loc.get("0.0", END).strip().lower(),
            }

            if(self.is_document_officiel == False):
                context["type_piece_bail"] = self.ty_pi_bail.get()
                context["num_piece_bail"] = self.nu_pi_bail.get().strip()
                context["date_delivrance_bail"] = self.da_de_bail.get().strip()

            doc.render(context)
            if(self.is_document_officiel == True):
                out = save_document(doc, self.pr_loc.get().strip(),
                                self.no_loc.get().strip(), "Habitation", "HO")
            else:
                out = save_document(doc, self.pr_loc.get().strip(),
                                self.no_loc.get().strip(), "Habitation", "HA")
            
            show_success(f"Contrat d'habitation généré :\n{out}")
            # self._reset()
        except FileNotFoundError:
            show_error("Template 'Habitation_py.docx' introuvable dans le dossier de l'application.")
        except Exception as e:
            show_error(f"Erreur inattendue :\n{e}")

# ─────────────────────────────────────────────
#  2. CONTRAT COMMERCIAL
# ─────────────────────────────────────────────
class CommercialForm(BaseForm):
    def __init__(self, master, is_document_officiel=True):
        super().__init__(master)
        self.is_document_officiel = is_document_officiel
        self._build()

    def _build(self):
        r = 0
        r = make_section_header(self, "Informations Bailleur", r, 0)

        self.cv_bail = StringVar(value="M.")
        self.pr_bail = StringVar()
        self.no_bail = StringVar()

        make_label(self, "Civilité", r, 0)
        make_label(self, "Prénom", r, 1)
        make_label(self, "Nom", r, 2)
        r += 1
        make_combo(self, self.cv_bail, ["M.", "Mme"], r, 0)
        make_entry(self, self.pr_bail, r, 1, placeholder="ex: Ibrahima")
        make_entry(self, self.no_bail, r, 2, placeholder="ex: Sow")
        r += 1

        if(self.is_document_officiel == False):
            self.ty_pi_bail  = StringVar(value="CNI")
            self.nu_pi_bail  = StringVar()
            self.da_de_bail  = StringVar()

            make_label(self, "Type de pièce", r, 0)
            make_label(self, "N° pièce", r, 1)
            make_label(self, "Date délivrance", r, 2)
            r += 1
            make_combo(self, self.ty_pi_bail, ["CNI", "PASSEPORT"], r, 0)
            make_entry(self, self.nu_pi_bail, r, 1, placeholder="Numéro de la pièce")
            make_date_picker(self, self.da_de_bail, r, 2)
            r += 1
        
        r = make_section_header(self, "Informations Locataire", r, 0)+1

        self.cv_loc = StringVar(value="M.")
        self.pr_loc = StringVar()
        self.no_loc = StringVar()
        self.ty_pi  = StringVar(value="CNI")
        self.nu_pi  = StringVar()
        self.da_de  = StringVar()

        make_label(self, "Civilité", r, 0)
        make_label(self, "Prénom", r, 1)
        make_label(self, "Nom", r, 2)
        r += 1
        make_combo(self, self.cv_loc, ["M.", "Mme"], r, 0)
        make_entry(self, self.pr_loc, r, 1, placeholder="ex: Aissatou")
        make_entry(self, self.no_loc, r, 2, placeholder="ex: Barry")
        r += 1

        make_label(self, "Type de pièce", r, 0)
        make_label(self, "N° pièce", r, 1)
        make_label(self, "Date délivrance", r, 2)
        r += 1
        make_combo(self, self.ty_pi, ["CNI", "PASSEPORT"], r, 0)
        make_entry(self, self.nu_pi, r, 1, placeholder="Numéro de la pièce")
        make_date_picker(self, self.da_de, r, 2)
        r += 1

        r = make_section_header(self, "Détails du Contrat Commercial", r, 0)

        self.mo_mm  = StringVar()
        self.mo_iav = StringVar()
        self.da_dbt  = StringVar()
        self.da_fin  = StringVar()
        self.da_ef  = StringVar()
        self.da_crt  = StringVar()

        make_label(self, "Montant mensuel (FCFA)", r, 0)
        make_label(self, "Mois d'avance", r, 2)
        r += 1
        make_entry(self, self.mo_mm,  r, 0, placeholder="ex: 75000")
        make_entry(self, self.mo_iav, r, 2, placeholder="ex: 3")
        r += 1

        make_label(self, "Date de création", r, 0)
        make_label(self, "Date d'effet", r, 2)
        r += 1
        make_date_picker(self, self.da_crt, r, 0)
        make_date_picker(self, self.da_ef, r, 2)
        r += 1

        make_label(self, "Adresse du bien", r, 0)
        make_label(self, "Adresse du locataire", r, 1)
        make_label(self, "Description du local", r, 2)
        r += 1
        self.tb_adr_bien = make_textbox(self, r, 0, height=80)
        self.tb_adr_loc = make_textbox(self, r, 1, height=80)
        self.tb_loc = make_textbox(self, r, 2, height=80)
        r += 1

        r = make_section_header(self, "Période du Contrat", r, 0)
        self.date_range = make_date_range(self, row=r)

        r += 1
        self._btn_row(self, r, self._create, self._reset)

    def _reset(self):
        for v in (self.cv_bail, self.cv_loc):
            v.set("M.")
        self.ty_pi.set("CNI")
        for v in (self.pr_bail, self.no_bail, self.pr_loc, self.no_loc,
                  self.nu_pi, self.da_de, self.mo_mm, self.mo_iav,
                  self.du_co, self.da_ef, self.da_crt, self.da_dbt, self.da_fin):
            v.set("")
        if(self.is_document_officiel == False):
            self.ty_pi_bail.set(""),
            self.nu_pi_bail.set(""),
            self.da_de_bail.set(""),
        
        self.tb_adr_bien.delete("0.0", END)
        self.tb_adr_loc.delete("0.0", END)
        self.tb_loc.delete("0.0", END)

    def _create(self):
        errors = []
        if not self.pr_bail.get().strip(): errors.append("Prénom bailleur requis")
        if not self.no_bail.get().strip(): errors.append("Nom bailleur requis")
        if not self.pr_loc.get().strip():  errors.append("Prénom locataire requis")
        if not self.no_loc.get().strip():  errors.append("Nom locataire requis")
        if not self.nu_pi.get().strip():   errors.append("N° pièce locataire requis")
        if not self.tb_adr_bien.get("0.0", END).strip(): errors.append("Adresse du local requise")
        if not self.tb_adr_loc.get("0.0", END).strip(): errors.append("Adresse du locataire requise")
        if not self.tb_loc.get("0.0", END).strip(): errors.append("Local requis")
        if(self.is_document_officiel == False and not self.nu_pi_bail.get().strip()): errors.append("N° pièce bailleur requis")
        if not validate_date(self.da_de.get()):
            errors.append("Date délivrance invalide (jj/mm/aaaa)")
        if not validate_date(self.da_ef.get()):
            errors.append("Date d'effet invalide (jj/mm/aaaa)")

        try:
            montant_mensuel = safe_int(self.mo_mm.get(), "Montant mensuel")
            mois_avance     = safe_int(self.mo_iav.get(), "Mois d'avance")
            montant_avance  = montant_mensuel * mois_avance
        except ValueError as e:
            errors.append(str(e))
            montant_mensuel = mois_avance = montant_avance = 0

        if errors:
            show_error("\n".join(f"• {e}" for e in errors))
            return

        try:
            if(self.is_document_officiel == True):
                doc = DocxTemplate(get_template_path("Commercial_py.docx"))
            else:
                doc = DocxTemplate(get_template_path("Commercial_anonyme_py.docx"))
            context = {
                "civilite_bail": self.cv_bail.get(),
                "prenom_bail":   set_first_letter_uppercase(self.pr_bail.get().strip().title()),
                "nom_bail":      set_first_letter_uppercase(self.no_bail.get().strip().upper()),
                "civilite_loc":  self.cv_loc.get(),
                "prenom_loc":    set_first_letter_uppercase(self.pr_loc.get().strip().title()),
                "nom_loc":       set_first_letter_uppercase(self.no_loc.get().strip().upper()),
                "type_piece":    "de la CNI" if self.ty_pi.get() == "CNI" else "du PSPT",
                "num_piece":     self.nu_pi.get().strip(),
                "date_delivrance": self.da_de.get().strip(),
                "montant_mensuel": f"{montant_mensuel:,}".replace(",", " "),
                "montant_avance":  f"{montant_avance:,}".replace(",", " "),
                "montant_mensuel_lettre": nw(montant_mensuel, lang="fr"),
                "montant_avance_lettre":  nw(montant_avance, lang="fr"),
                "mois_avance":       str(mois_avance).zfill(2),
                "mois_avance_lettre": nw(mois_avance, lang="fr"),
                "duree_contrat": str(self.date_range["duree"].get()).zfill(2),
                "duree_contrat_lettre": nw(self.date_range["duree"].get(), lang="fr"),
                "date_debut": self.date_range["date_debut"].get(),
                "date_fin": self.date_range["date_fin"].get(),
                "unite": "ans" if self.date_range["unite"].get() == "annee" else "mois",
                "date_effet": self.da_ef.get().strip(),
                "date_creation": self.da_crt.get().strip(),
                "adresse_local": self.tb_adr_bien.get("0.0", END).strip(),
                "adresse_locataire": self.tb_adr_loc.get("0.0", END).strip(),
                "local": self.tb_loc.get("0.0", END).strip(),
            }
            if(self.is_document_officiel == False):
                context["type_piece_bail"] = self.ty_pi_bail.get()
                context["num_piece_bail"] = self.nu_pi_bail.get().strip()
                context["date_delivrance_bail"] = self.da_de_bail.get().strip()

            doc.render(context)

            if(self.is_document_officiel == True):
                out = save_document(doc, self.pr_loc.get().strip(),
                                    self.no_loc.get().strip(), "Commercial", "CO")
            else:
                out = save_document(doc, self.pr_loc.get().strip(),
                                    self.no_loc.get().strip(), "Commercial", "CA")
                
            show_success(f"Contrat commercial généré :\n{out}")

        except FileNotFoundError:
            show_error("Template 'Commercial_py.docx' introuvable dans le dossier de l'application.")
        except Exception as e:
            show_error(f"Erreur inattendue :\n{e}")


# ─────────────────────────────────────────────
#  3. MANDAT DE GÉRANCE
# ─────────────────────────────────────────────
class GeranceForm(BaseForm):
    def __init__(self, master):
        super().__init__(master)
        self._build()

    def _build(self):
        r = 0
        r = make_section_header(self, "Informations du Mandant", r, 0)

        self.cv_bail = StringVar(value="M.")
        self.pr_bail = StringVar()
        self.no_bail = StringVar()
        self.da_ef = StringVar()
        self.da_crt  = StringVar()

        make_label(self, "Civilité", r, 0)
        make_label(self, "Prénom", r, 1)
        make_label(self, "Nom", r, 2)
        r += 1
        make_combo(self, self.cv_bail, ["M.", "Mme"], r, 0)
        make_entry(self, self.pr_bail, r, 1, placeholder="ex: Ousmane")
        make_entry(self, self.no_bail, r, 2, placeholder="ex: Fall")
        r += 1

        make_label(self, "Adresse", r, 1, columnspan=2)
        r += 1
        self.tb_adr = make_textbox(self, r, 1, height=80, columnspan=1)
        r += 1

        r = make_section_header(self, "Pièce d'Identité", r, 0)

        self.ty_pi = StringVar(value="CNI")
        self.nu_pi = StringVar()
        self.da_de = StringVar()

        make_label(self, "Type de pièce", r, 0)
        make_label(self, "N° pièce", r, 1)
        make_label(self, "Date délivrance", r, 2)
        r += 1
        make_combo(self, self.ty_pi, ["CNI", "PASSEPORT"], r, 0)
        make_entry(self, self.nu_pi, r, 1, placeholder="Numéro de la pièce")
        make_date_picker(self, self.da_de, r, 2)
        r += 1

        r = make_section_header(self, "Date d'effet", r, 0)

        make_label(self, "Date de création", r, 0)
        make_label(self, "Date d'effet", r, 2)
        r += 1
        make_date_picker(self, self.da_crt, r, 0)
        make_date_picker(self, self.da_ef, r, 2)
        r += 1

        r = make_section_header(self, "Période du Contrat", r, 0)
        self.date_range = make_date_range(self, row=r)
        r += 1

        self._btn_row(self, r, self._create, self._reset)

    def _reset(self):
        self.cv_bail.set("M.")
        self.ty_pi.set("CNI")
        for v in (self.pr_bail, self.no_bail, self.nu_pi, self.da_de, self.da_ef, 
                  self.da_ef):
            v.set("")
        self.tb_adr.delete("0.0", END)

    def _create(self):
        errors = []
        if not self.pr_bail.get().strip(): errors.append("Prénom requis")
        if not self.no_bail.get().strip(): errors.append("Nom requis")
        if not self.nu_pi.get().strip():   errors.append("N° pièce requis")
        if not self.tb_adr.get("0.0", END).strip(): errors.append("Adresse requise")
        if not validate_date(self.da_de.get()):
            errors.append("Date délivrance invalide (jj/mm/aaaa)")
        if not validate_date(self.da_ef.get()):
            errors.append("Date d'effet invalide (jj/mm/aaaa)")

        if errors:
            show_error("\n".join(f"• {e}" for e in errors))
            return

        try:
            doc = DocxTemplate(get_template_path("gerance_py.docx"))
            context = {
                "civilite":       self.cv_bail.get(),
                "prenom":         set_first_letter_uppercase(self.pr_bail.get().strip().title()),
                "nom":            set_first_letter_uppercase(self.no_bail.get().strip().upper()),
                "type_piece":     "de la CNI" if self.ty_pi.get() == "CNI" else "du PSPT",
                "num_piece":      self.nu_pi.get().strip(),
                "date_delivrance": self.da_de.get().strip(),
                "date_effet":      self.da_ef.get().strip(),
                "date_creation":      self.da_crt.get().strip(),
                "adresse":         self.tb_adr.get("0.0", END).strip(),
                "duree": str(self.date_range["duree"].get()).zfill(2),
                "duree_lettre": nw(self.date_range["duree"].get(), lang="fr"),
                "date_debut": self.date_range["date_debut"].get(),
                "date_fin": self.date_range["date_fin"].get(),
                "unite": "ans" if self.date_range["unite"].get() == "annee" else "mois",
            }
            doc.render(context)
            out = save_document(doc, self.pr_bail.get().strip(),
                                self.no_bail.get().strip(), "Gerance", "MG")
            show_success(f"Mandat de gérance généré :\n{out}")
        except FileNotFoundError:
            show_error("Template 'gerance_py.docx' introuvable dans le dossier de l'application.")
        except Exception as e:
            show_error(f"Erreur inattendue :\n{e}")


# ─────────────────────────────────────────────
#  4. PROCURATION
# ─────────────────────────────────────────────
class ProcurationForm(BaseForm):
    def __init__(self, master):
        super().__init__(master)
        self._build()

    def _build(self):
        r = 0
        r = make_section_header(self, "Informations du Mandant", r, 0)

        self.cv_bail = StringVar(value="M.")
        self.pr_bail = StringVar()
        self.no_bail = StringVar()

        make_label(self, "Civilité", r, 0)
        make_label(self, "Prénom", r, 1)
        make_label(self, "Nom", r, 2)
        r += 1
        make_combo(self, self.cv_bail, ["M.", "Mme"], r, 0)
        make_entry(self, self.pr_bail, r, 1, placeholder="ex: Cheikh")
        make_entry(self, self.no_bail, r, 2, placeholder="ex: Mbaye")
        r += 1

        make_label(self, "Adresse", r, 1, columnspan=2)
        r += 1
        self.tb_adr = make_textbox(self, r, 1, height=80, columnspan=1)
        r += 1

        r = make_section_header(self, "Pièce d'Identité", r, 0)

        self.ty_pi = StringVar(value="CNI")
        self.nu_pi = StringVar()
        self.da_de = StringVar()

        make_label(self, "Type de pièce", r, 0)
        make_label(self, "N° pièce", r, 1)
        make_label(self, "Date délivrance", r, 2)
        r += 1
        make_combo(self, self.ty_pi, ["CNI", "PASSEPORT"], r, 0)
        make_entry(self, self.nu_pi, r, 1, placeholder="Numéro de la pièce")
        make_date_picker(self, self.da_de, r, 2)
        r += 1

        r = make_section_header(self, "Date de Prise d'effet", r, 0)

        self.da_crt = StringVar()
        make_label(self, "Date de création ", r, 0)
        r += 1
        make_date_picker(self, self.da_crt, r, 0)
        r += 1

        self._btn_row(self, r, self._create, self._reset)

    def _reset(self):
        self.cv_bail.set("M.")
        self.ty_pi.set("CNI")
        for v in (self.pr_bail, self.no_bail, self.nu_pi, self.da_de, self.da_crt):
            v.set("")
        self.tb_adr.delete("0.0", END)

    def _create(self):
        errors = []
        if not self.pr_bail.get().strip(): errors.append("Prénom requis")
        if not self.no_bail.get().strip(): errors.append("Nom requis")
        if not self.nu_pi.get().strip():   errors.append("N° pièce requis")
        if not self.tb_adr.get("0.0", END).strip(): errors.append("Adresse requise")
        if not validate_date(self.da_de.get()):
            errors.append("Date délivrance invalide (jj/mm/aaaa)")
        if not validate_date(self.da_crt.get()):
            errors.append("Date d'effet invalide (jj/mm/aaaa)")

        if errors:
            show_error("\n".join(f"• {e}" for e in errors))
            return

        try:
            doc = DocxTemplate(get_template_path("procuration_py.docx"))
            context = {
                "civilite":        self.cv_bail.get(),
                "prenom":          set_first_letter_uppercase(self.pr_bail.get().strip().title()),
                "nom":             set_first_letter_uppercase(self.no_bail.get().strip().upper()),
                "type_piece":      "de la CNI" if self.ty_pi.get() == "CNI" else "du PSPT",
                "num_piece":       self.nu_pi.get().strip(),
                "date_delivrance": self.da_de.get().strip(),
                "date_creation":   self.da_crt.get().strip(),
                "adresse":         self.tb_adr.get("0.0", END).strip(),
            }
            doc.render(context)
            out = save_document(doc, self.pr_bail.get().strip(),
                                self.no_bail.get().strip(), "Procuration", "PO")
            show_success(f"Procuration générée :\n{out}")
        except FileNotFoundError:
            show_error("Template 'procuration_py.docx' introuvable dans le dossier de l'application.")
        except Exception as e:
            show_error(f"Erreur inattendue :\n{e}")


# ─────────────────────────────────────────────
#  4. MISE EN DEMEURE
# ─────────────────────────────────────────────
class MiseEnDemeureForm(BaseForm):
    def __init__(self, master):
        super().__init__(master)
        self._build()

    def _build(self):
        r = 0
        r = make_section_header(self, "Informations locataire", r, 0)

        self.cv_loc = StringVar(value="M.")
        self.pr_loc = StringVar()
        self.no_loc = StringVar()
        self.mon_du = StringVar()
        self.mois_du = StringVar()
        self.da_crt = StringVar()

        make_label(self, "Civilité", r, 0)
        make_label(self, "Prénom", r, 1)
        make_label(self, "Nom", r, 2)
        r += 1
        make_combo(self, self.cv_loc, ["M.", "Mme"], r, 0)
        make_entry(self, self.pr_loc, r, 1, placeholder="ex: Cheikh")
        make_entry(self, self.no_loc, r, 2, placeholder="ex: Mbaye")
        r += 1

        make_label(self, "Adresse", r, 1, columnspan=2)
        r += 1
        self.tb_adr = make_textbox(self, r, 1, height=80, columnspan=1)
        r += 1


        r = make_section_header(self, "Période de la sommation", r, 0)
        make_label(self, "Date de création ", r, 0)
        r += 1
        make_date_picker(self, self.da_crt, r, 0)
        r += 1

        r = make_section_header(self, "Information de redevance", r, 0)
        make_label(self, "Montant", r, 0)
        make_label(self, "Nombre de mois", r, 2)
        r += 1
        
        make_entry(self, self.mon_du, r, 0, placeholder="200000")
        make_entry(self, self.mois_du, r, 2, placeholder="2")
        r += 1

        r = make_section_header(self, "Détails des mois dus", r, 0)
        make_label(self, "Mois dus", r, 0, columnspan=2)
        r += 1
        self.li_mois_du = make_textbox(self, r, 0, height=80, columnspan=4)
        r += 1

        self._btn_row(self, r, self._create, self._reset)

    def _reset(self):
        self.cv_loc.set("M.")
        for v in (self.pr_loc, self.no_loc, self.da_crt, self.mon_du, self.mois_du):
            v.set("")
        self.tb_adr.delete("0.0", END)
        self.li_mois_du.delete("0.0", END)

    def _create(self):
        errors = []
        if not self.pr_loc.get().strip(): errors.append("Prénom requis")
        if not self.no_loc.get().strip(): errors.append("Nom requis")
        if not self.mois_du.get().strip(): errors.append("Nombre de mois dû requis")
        if not self.mon_du.get().strip(): errors.append("Montant dû requis")
        if not self.tb_adr.get("0.0", END).strip(): errors.append("Adresse requise")
        if not self.li_mois_du.get("0.0", END).strip(): errors.append("Liste des mois dus requise")
        if not validate_date(self.da_crt.get()):
            errors.append("Date d'effet invalide (jj/mm/aaaa)")
        
        try:
            montant_du = safe_int(self.mon_du.get().strip(), "Montant")
            mois_du     = safe_int(self.mois_du.get().strip(), "Mois dus")
        except ValueError as e:
            errors.append(str(e))
            montant_du = mois_du = 0

        if errors:
            show_error("\n".join(f"• {e}" for e in errors))
            return
    
        try:
            doc = DocxTemplate(get_template_path("mise_en_demeure_py.docx"))
            context = {
                "civilite":        self.cv_loc.get(),
                "prenom":          set_first_letter_uppercase(self.pr_loc.get().strip().title()),
                "nom":             set_first_letter_uppercase(self.no_loc.get().strip().upper()),
                "date_creation":   self.da_crt.get().strip(),
                "adresse":         self.tb_adr.get("0.0", END).strip(),
                "montant_du_lettre": nw(montant_du, lang="fr"),
                "montant_du": f"{montant_du:,}".replace(",", " "),
                "mois_du": str(mois_du).zfill(2),
                "mois_du_lettre": nw(mois_du, lang="fr"),
                "liste_mois_du": get_month_in_letter(self.li_mois_du.get("0.0", END).strip()),
                "complete_civilite" : "Monsieur" if self.cv_loc.get() == "M." else "Madame"
            }
            doc.render(context)
            out = save_document(doc, self.pr_loc.get().strip(),
                                self.no_loc.get().strip(), "MiseEnDemeure", "MED")
            show_success(f"Mise en demeure générée :\n{out}")
        except FileNotFoundError:
            show_error("Template 'mise_en_demeure_py.docx' introuvable dans le dossier de l'application.")
        except ValueError as e:
            show_error(str(e))
        except Exception as e:
            show_error(f"Erreur inattendue :\n{e}")


# ─────────────────────────────────────────────
#  4. Recconnaissance de dette
# ─────────────────────────────────────────────
class ReconnaissDetteForm(BaseForm):
    def __init__(self, master):
        super().__init__(master)
        self._build()

    def _build(self):
        r = 0
        r = make_section_header(self, "Informations créancier", r, 0)

        self.cv_bail = StringVar(value="M.")
        self.pr_bail = StringVar()
        self.no_bail = StringVar()
        # self.ty_pi_bail  = StringVar(value="CNI")
        # self.nu_pi_bail  = StringVar()
        # self.da_de_bail  = StringVar()

        make_label(self, "Civilité", r, 0)
        make_label(self, "Prénom", r, 1)
        make_label(self, "Nom", r, 2)
        r += 1
        make_combo(self, self.cv_bail, ["M.", "Mme"], r, 0)
        make_entry(self, self.pr_bail, r, 1, placeholder="ex: Mamadou")
        make_entry(self, self.no_bail, r, 2, placeholder="ex: Diallo")
        r += 1

        # make_label(self, "Type de pièce", r, 0)
        # make_label(self, "N° pièce", r, 1)
        # make_label(self, "Date délivrance", r, 2)
        # r += 1
        # make_combo(self, self.ty_pi_bail, ["CNI", "PASSEPORT"], r, 0)
        # make_entry(self, self.nu_pi_bail, r, 1, placeholder="Numéro de la pièce")
        # make_date_picker(self, self.da_de_bail, r, 2)
        # r += 1

        r = make_section_header(self, "Informations déditeur", r, 0)

        self.cv_loc = StringVar(value="M.")
        self.pr_loc = StringVar()
        self.no_loc = StringVar()
        self.ty_pi  = StringVar(value="CNI")
        self.nu_pi  = StringVar()
        self.da_de  = StringVar()

        make_label(self, "Civilité", r, 0)
        make_label(self, "Prénom", r, 1)
        make_label(self, "Nom", r, 2)
        r += 1
        make_combo(self, self.cv_loc, ["M.", "Mme"], r, 0)
        make_entry(self, self.pr_loc, r, 1, placeholder="ex: Fatou")
        make_entry(self, self.no_loc, r, 2, placeholder="ex: Ndiaye")
        r += 1

        make_label(self, "Type de pièce", r, 0)
        make_label(self, "N° pièce", r, 1)
        make_label(self, "Date délivrance", r, 2)
        r += 1
        make_combo(self, self.ty_pi, ["CNI", "PASSEPORT"], r, 0)
        make_entry(self, self.nu_pi, r, 1, placeholder="Numéro de la pièce")
        # make_entry(self, self.da_de, r, 2, placeholder="jj/mm/aaaa")
        make_date_picker(self, self.da_de, r, 2)
        r += 1

        r = make_section_header(self, "Informations local", r, 0)
    
        make_label(self, "Adresse du bien", r, 0)
        make_label(self, "Description du local", r, 2)
        r += 1
        self.tb_adr = make_textbox(self, r, 0, height=80)
        self.tb_loc = make_textbox(self, r, 2, height=80)
        r += 1

        r = make_section_header(self, "Evaluation dette", r, 0)
        
        self.mo_du  = StringVar()
        self.mois_du = StringVar()

        make_label(self, "Montant dû (FCFA)", r, 0)
        make_label(self, "Nombre de mois", r, 2)
        r += 1
        
        make_entry(self, self.mo_du,  r, 0, placeholder="ex: 75000")
        make_entry(self, self.mois_du, r, 2, placeholder="2")
        r += 1

        r = make_section_header(self, "Période de la reconnaissance", r, 0)

        self.da_crt  = StringVar()
        make_label(self, "Date de création", r, 0)
        r += 1
        make_date_picker(self, self.da_crt, r, 0)
        r += 1

        r += 1
        self._btn_row(self, r, self._create, self._reset)

    def _reset(self):
        for v in (self.cv_bail, self.cv_loc):
            v.set("M.")
        self.ty_pi.set("CNI")
        self.ty_pi_bail.set("CNI")
        for v in (self.pr_bail, self.no_bail,
                   self.pr_loc, self.no_loc, self.nu_pi, self.da_de, self.mo_du,
                  self.da_crt,):
            v.set("")
        
        self.tb_adr.delete("0.0", END)
        self.tb_loc.delete("0.0", END)

    def _create(self):
        errors = []
        if not self.pr_bail.get().strip(): errors.append("Prénom bailleur requis")
        if not self.no_bail.get().strip(): errors.append("Nom bailleur requis")
        if not self.pr_loc.get().strip():  errors.append("Prénom locataire requis")
        if not self.no_loc.get().strip():  errors.append("Nom locataire requis")
        if not self.nu_pi.get().strip():   errors.append("N° pièce locataire requis")
        if not self.tb_adr.get("0.0", END).strip(): errors.append("Adresse requise")
        if not self.mois_du.get().strip(): errors.append("Nombre de mois dû requis")

        try:
            montant_du = safe_int(self.mo_du.get(), "Montant dû")
            mois_du     = safe_int(self.mois_du.get().strip(), "Mois dus")
        except ValueError as e:
            errors.append(str(e))
            montant_du = mois_du = 0

        if errors:
            show_error("\n".join(f"• {e}" for e in errors))
            return

        try:

            doc = DocxTemplate(get_template_path("ReconnaissanceDette_py.docx"))
            context = {
                "civilite_bail": self.cv_bail.get(),
                "prenom_bail":   set_first_letter_uppercase(self.pr_bail.get().strip().title()),
                "nom_bail":      set_first_letter_uppercase(self.no_bail.get().strip().upper()),
                # "type_piece_bail": self.ty_pi_bail.get(),
                # "num_piece_bail": self.nu_pi_bail.get().strip(),
                # "date_delivrance_bail": self.da_de_bail.get().strip(),
                "civilite_loc":  self.cv_loc.get(),
                "prenom_loc":    set_first_letter_uppercase(self.pr_loc.get().strip().title()),
                "nom_loc":       set_first_letter_uppercase(self.no_loc.get().strip().upper()),
                "type_piece":    "de la CNI" if self.ty_pi.get() == "CNI" else "du PSPT",
                "num_piece":     self.nu_pi.get().strip(),
                "date_delivrance": self.da_de.get().strip(),
                "montant_du": f"{montant_du:,}".replace(",", " "),
                "montant_du_lettre": nw(montant_du, lang="fr"),
                "mois_du": str(mois_du).zfill(2),
                "mois_du_lettre": nw(mois_du, lang="fr"),
                "date_creation": self.da_crt.get().strip(),
                "adresse": self.tb_adr.get("0.0", END).strip(),
                "local":   correction_linguistique(self.tb_loc.get("0.0", END)),
            }
                

            doc.render(context)
            out = save_document(doc, self.pr_loc.get().strip(),
                                self.no_loc.get().strip(), "ReconnaissanceDette", "RD")

            show_success(f"Reconnaissance de dette générée :\n{out}")
            # self._reset()
        except FileNotFoundError:
            show_error("Template 'ReconnaissanceDette_py.docx' introuvable dans le dossier de l'application.")
        except Exception as e:
            show_error(f"Erreur inattendue :\n{e}")
# ─────────────────────────────────────────────
#  MAIN APPLICATION WINDOW
# ─────────────────────────────────────────────
# class ABLSApp(ctk.CTk):
#     PAGES_OFFICIELLELE = [
#         ("Habitation",  HabitationForm),
#         ("Commercial",  CommercialForm),
#         ("Gérance",     GeranceForm),
#         ("Procuration", ProcurationForm),
#     ]
#     PAGES_ANONYME = [
#         ("Habitation",  HabitationForm(is_document_officiel=false)),
#         ("Commercial",  CommercialForm(is_document_officiel=false)),
#     ]

#     def __init__(self):
#         super().__init__()
#         self.title("ABLS – Gestion de Documents Immobiliers")
#         self.geometry("1100x750+100+30")
#         self.configure(fg_color=DARK_BG)
#         self.minsize(900, 600)

#         self._current_page = None
#         self._nav_buttons  = {}
#         self._build_layout()
#         self._show_page(0)

#     # ── Layout ────────────────────────────────
#     def _build_layout(self):
#         self.grid_columnconfigure(1, weight=1)
#         self.grid_rowconfigure(1, weight=1)

#         # Top header bar
#         header = ctk.CTkFrame(self, fg_color=PANEL_BG, corner_radius=0, height=64)
#         header.grid(row=0, column=0, columnspan=2, sticky="ew")
#         header.grid_propagate(False)
#         header.columnconfigure(1, weight=1)

#         # Logo / brand
#         logo_lbl = ctk.CTkLabel(header,
#                                 text="  ABLS  Document",
#                                 font=("Georgia", 22, "bold"),
#                                 text_color=ACCENT)
#         logo_lbl.grid(row=0, column=0, padx=24, pady=14, sticky="w")

#         # Subtitle
#         sub_lbl = ctk.CTkLabel(header,
#                                text="Gestion de documents immobiliers",
#                                font=("Georgia", 12),
#                                text_color=TEXT_SECONDARY)
#         sub_lbl.grid(row=0, column=1, padx=0, pady=14, sticky="w")

#         # Date
#         today = datetime.now().strftime("%d %B %Y")
#         date_lbl = ctk.CTkLabel(header, text=today, font=("Georgia", 12),
#                                 text_color=TEXT_SECONDARY)
#         date_lbl.grid(row=0, column=2, padx=24, pady=14, sticky="e")

#         # Left sidebar navigation
#         sidebar = ctk.CTkFrame(self, fg_color=PANEL_BG, corner_radius=0, width=210)
#         sidebar.grid(row=1, column=0, sticky="nsew")
#         sidebar.grid_propagate(False)
#         sidebar.columnconfigure(0, weight=1)

#         r = 0
#         nav_title_off = ctk.CTkLabel(sidebar, text="DOCUMENTS OFFICIELS",
#                                  font=("Georgia", 10, "bold"),
#                                  text_color=TEXT_SECONDARY)
#         nav_title_off.grid(row=r, column=0, padx=20, pady=(24, 8), sticky="w")

#         r += 1

#         for i, (label, _) in enumerate(self.PAGES_OFFICIELLELE):
#             btn = ctk.CTkButton(sidebar, text=label, font=NAV_FONT,
#                                 anchor="w", corner_radius=8,
#                                 fg_color="transparent",
#                                 hover_color=CARD_BG,
#                                 text_color=TEXT_SECONDARY,
#                                 height=44,
#                                 command=lambda idx=i: self._show_page(idx))
#             btn.grid(row=i+1, column=0, padx=12, pady=3, sticky="ew")
#             self._nav_buttons[i] = btn
#             r += 1

#         # Separator
#         sep = ctk.CTkFrame(sidebar, fg_color=BORDER_COLOR, height=1)
#         sep.grid(row=r+1, column=0, padx=12,
#                  pady=(16, 8), sticky="ew")

#         r += 1

#         nav_title_ano = ctk.CTkLabel(sidebar, text="DOCUMENTS ANONYMES",
#                                  font=("Georgia", 10, "bold"),
#                                  text_color=TEXT_SECONDARY)
#         nav_title_ano.grid(row=r+1, column=0, padx=20, pady=(24, 8), sticky="w")

#         r += 1

#         for i, (label, _) in enumerate(self.PAGES_ANONYME):
#             btn = ctk.CTkButton(sidebar, text=label, font=NAV_FONT,
#                                 anchor="w", corner_radius=8,
#                                 fg_color="transparent",
#                                 hover_color=CARD_BG,
#                                 text_color=TEXT_SECONDARY,
#                                 height=44,
#                                 command=lambda idx=i: self._show_page(idx))
#             btn.grid(row=r+1, column=0, padx=12, pady=3, sticky="ew")
#             self._nav_buttons[i] = btn
#             r += 1

#         # Separator
#         sep = ctk.CTkFrame(sidebar, fg_color=BORDER_COLOR, height=1)
#         sep.grid(row=r+1, column=0, padx=12,
#                  pady=(16, 8), sticky="ew")
        
#         r += 1

#         version_lbl = ctk.CTkLabel(sidebar, text="v2.0  •  ABLS",
#                                    font=("Georgia", 10),
#                                    text_color=BORDER_COLOR)
#         version_lbl.grid(row=r, column=0,
#                          padx=20, pady=4, sticky="w")

#         r += 1

#         # Content area
#         self._content = ctk.CTkFrame(self, fg_color=DARK_BG, corner_radius=0)
#         self._content.grid(row=1, column=1, sticky="nsew", padx=0, pady=0)
#         self._content.grid_columnconfigure(0, weight=1)
#         self._content.grid_rowconfigure(1, weight=1)

#         # Page title label inside content
#         self._page_title = ctk.CTkLabel(self._content, text="",
#                                         font=TITLE_FONT,
#                                         text_color=TEXT_PRIMARY)
#         self._page_title.grid(row=0, column=0, padx=30, pady=(24, 8), sticky="w")

#     # ── Navigation ────────────────────────────
#     def _show_page(self, index):
#         # Destroy old page
#         if self._current_page is not None:
#             self._current_page.destroy()

#         # Update nav button styles
#         for i, btn in self._nav_buttons.items():
#             if i == index:
#                 btn.configure(fg_color=CARD_BG, text_color=ACCENT,
#                               border_width=2, border_color=ACCENT)
#             else:
#                 btn.configure(fg_color="transparent",
#                               text_color=TEXT_SECONDARY,
#                               border_width=0)

#         label, FormClass = self.PAGES_OFFICIELLELE[index]
#         self._page_title.configure(text=label)

#         form = FormClass(self._content)
#         form.grid(row=1, column=0, sticky="nsew", padx=0, pady=0)
#         self._current_page = form


class ABLSApp(ctk.CTk):
    PAGES_OFFICIEL = [
        ("Habitation",  partial(HabitationForm,  is_document_officiel=True)),
        ("Commercial",  partial(CommercialForm,   is_document_officiel=True)),
        ("Mise en demeure", partial(MiseEnDemeureForm)),
        ("Gérance",     partial(GeranceForm)),
        ("Procuration", partial(ProcurationForm)),
        ("Reconnaisance de dette", partial(ReconnaissDetteForm)),
        
    ]
    PAGES_ANONYME = [
        ("Habitation",  partial(HabitationForm,  is_document_officiel=False)),
        ("Commercial",  partial(CommercialForm,  is_document_officiel=False)),
    ]

    def __init__(self):
        super().__init__()
        self.title("ABLS – Gestion de Documents Immobiliers")
        self.geometry("1100x750+100+30")
        self.configure(fg_color=DARK_BG)
        self.minsize(900, 600)

        self._all_pages = (
            [("OFFICIEL", label, cls) for label, cls in self.PAGES_OFFICIEL] +
            [("ANONYME",  label, cls) for label, cls in self.PAGES_ANONYME]
        )

        self._current_page = None
        self._nav_buttons  = {}
        self._build_layout()
        self._show_page(0)

    def _build_layout(self):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # ── Header ───────────────────────────────────────────
        header = ctk.CTkFrame(self, fg_color=PANEL_BG, corner_radius=0, height=64)
        header.grid(row=0, column=0, columnspan=2, sticky="ew")
        header.grid_propagate(False)
        header.columnconfigure(1, weight=1)

        ctk.CTkLabel(header, text="  ABLS  Document",
                     font=("Georgia", 22, "bold"),
                     text_color=ACCENT).grid(row=0, column=0, padx=24, pady=14, sticky="w")

        ctk.CTkLabel(header, text="Gestion de documents immobiliers",
                     font=("Georgia", 12),
                     text_color=TEXT_SECONDARY).grid(row=0, column=1, padx=0, pady=14, sticky="w")

        ctk.CTkLabel(header, text=datetime.now().strftime("%d %B %Y"),
                     font=("Georgia", 12),
                     text_color=TEXT_SECONDARY).grid(row=0, column=2, padx=24, pady=14, sticky="e")

        # ── Sidebar ──────────────────────────────────────────
        sidebar = ctk.CTkFrame(self, fg_color=PANEL_BG, corner_radius=0, width=210)
        sidebar.grid(row=1, column=0, sticky="nsew")
        sidebar.grid_propagate(False)
        sidebar.columnconfigure(0, weight=1)

        r = 0

        # Section Officiels
        ctk.CTkLabel(sidebar, text="DOCUMENTS OFFICIELS",
                     font=("Georgia", 10, "bold"),
                     text_color=TEXT_SECONDARY).grid(row=r, column=0, padx=20, pady=(24, 8), sticky="w")
        r += 1

        officiel_pages = [(i, label, cls)
                          for i, (cat, label, cls) in enumerate(self._all_pages)
                          if cat == "OFFICIEL"]

        for global_idx, label, _ in officiel_pages:
            btn = ctk.CTkButton(sidebar, text=label, font=NAV_FONT,
                                anchor="w", corner_radius=8,
                                fg_color="transparent", hover_color=CARD_BG,
                                text_color=TEXT_SECONDARY, height=44,
                                command=lambda idx=global_idx: self._show_page(idx))
            btn.grid(row=r, column=0, padx=12, pady=3, sticky="ew")
            self._nav_buttons[global_idx] = btn
            r += 1

        # Séparateur
        ctk.CTkFrame(sidebar, fg_color=BORDER_COLOR, height=1).grid(
            row=r, column=0, padx=12, pady=(16, 8), sticky="ew")
        r += 1

        # Section Anonymes
        ctk.CTkLabel(sidebar, text="DOCUMENTS ANONYMES",
                     font=("Georgia", 10, "bold"),
                     text_color=TEXT_SECONDARY).grid(row=r, column=0, padx=20, pady=(8, 8), sticky="w")
        r += 1

        anonyme_pages = [(i, label, cls)
                         for i, (cat, label, cls) in enumerate(self._all_pages)
                         if cat == "ANONYME"]

        for global_idx, label, _ in anonyme_pages:
            btn = ctk.CTkButton(sidebar, text=label, font=NAV_FONT,
                                anchor="w", corner_radius=8,
                                fg_color="transparent", hover_color=CARD_BG,
                                text_color=TEXT_SECONDARY, height=44,
                                command=lambda idx=global_idx: self._show_page(idx))
            btn.grid(row=r, column=0, padx=12, pady=3, sticky="ew")
            self._nav_buttons[global_idx] = btn
            r += 1

        # Séparateur bas
        ctk.CTkFrame(sidebar, fg_color=BORDER_COLOR, height=1).grid(
            row=r, column=0, padx=12, pady=(16, 8), sticky="ew")
        r += 1

        ctk.CTkLabel(sidebar, text="v2.0  •  ABLS",
                     font=("Georgia", 10),
                     text_color=BORDER_COLOR).grid(row=r, column=0, padx=20, pady=4, sticky="w")

        # ── Contenu principal ─────────────────────────────────
        self._content = ctk.CTkFrame(self, fg_color=DARK_BG, corner_radius=0)
        self._content.grid(row=1, column=1, sticky="nsew")
        self._content.grid_columnconfigure(0, weight=1)
        self._content.grid_rowconfigure(1, weight=1)

        self._page_title = ctk.CTkLabel(self._content, text="",
                                        font=TITLE_FONT, text_color=TEXT_PRIMARY)
        self._page_title.grid(row=0, column=0, padx=30, pady=(24, 8), sticky="w")

    def _show_page(self, index):
        if self._current_page is not None:
            self._current_page.destroy()

        # Mise à jour des boutons nav
        for i, btn in self._nav_buttons.items():
            if i == index:
                btn.configure(fg_color=CARD_BG, text_color=ACCENT,
                              border_width=2, border_color=ACCENT)
            else:
                btn.configure(fg_color="transparent",
                              text_color=TEXT_SECONDARY, border_width=0)

        cat, label, FormClass = self._all_pages[index]
        self._page_title.configure(text=f"{label}  —  {'Officiel' if cat == 'OFFICIEL' else 'Anonyme'}")

        form = FormClass(self._content)
        form.grid(row=1, column=0, sticky="nsew")
        self._current_page = form

# ─────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────
if __name__ == "__main__":
    app = ABLSApp()
    app.mainloop()

