import wx
import os
from docx import Document
from converter import pdf_to_text, text_to_docx, docx_to_pdf, pdf_to_docx, detect_direction


def _ensure_extension(path, ext):
    if not path.lower().endswith(ext.lower()):
        path += ext
    return path


LANGUAGES = {
    "title": {
        "ar": "EasyConverter - محول PDF / Word",
        "en": "EasyConverter - PDF / Word Converter",
        "fr": "EasyConverter - Convertisseur PDF / Word",
    },
    "open_pdf": {"ar": "فتح PDF", "en": "Open PDF", "fr": "Ouvrir PDF"},
    "open_word": {"ar": "فتح Word", "en": "Open Word", "fr": "Ouvrir Word"},
    "pdf_to_word": {"ar": "PDF إلى Word", "en": "PDF to Word", "fr": "PDF vers Word"},
    "word_to_pdf": {"ar": "Word إلى PDF", "en": "Word to PDF", "fr": "Word vers PDF"},
    "save_as": {"ar": "حفظ باسم...", "en": "Save as...", "fr": "Enregistrer sous..."},
    "clear": {"ar": "مسح", "en": "Clear", "fr": "Effacer"},
    "font_size": {"ar": "حجم الخط:", "en": "Font Size:", "fr": "Taille police:"},
    "lang_menu": {
        "ar": "اللغة",
        "en": "Language",
        "fr": "Langue",
    },
    "choose_pdf": {"ar": "اختر PDF", "en": "Choose PDF", "fr": "Choisir PDF"},
    "choose_word": {
        "ar": "اختر Word",
        "en": "Choose Word File",
        "fr": "Choisir Word",
    },
    "save_word": {
        "ar": "حفظ Word",
        "en": "Save Word File",
        "fr": "Enregistrer Word",
    },
    "save_pdf": {
        "ar": "حفظ PDF",
        "en": "Save PDF File",
        "fr": "Enregistrer PDF",
    },
    "save_as_title": {
        "ar": "حفظ باسم",
        "en": "Save As",
        "fr": "Enregistrer sous",
    },
    "success": {"ar": "نجاح", "en": "Success", "fr": "Succès"},
    "error": {"ar": "خطأ", "en": "Error", "fr": "Erreur"},
    "warning": {"ar": "تحذير", "en": "Warning", "fr": "Avertissement"},
    "word_loaded": {
        "ar": "تم تحميل ملف Word.",
        "en": "Word file loaded.",
        "fr": "Fichier Word chargé.",
    },
    "saved": {"ar": "تم الحفظ:\n{}", "en": "Saved:\n{}", "fr": "Enregistré:\n{}"},
    "word_saved": {
        "ar": "تم حفظ ملف Word:\n{}",
        "en": "Word file saved:\n{}",
        "fr": "Fichier Word enregistré:\n{}",
    },
    "pdf_saved": {
        "ar": "تم حفظ ملف PDF:\n{}",
        "en": "PDF file saved:\n{}",
        "fr": "Fichier PDF enregistré:\n{}",
    },
    "no_text": {
        "ar": "لا يوجد نص للحفظ.",
        "en": "No text to save.",
        "fr": "Aucun texte à enregistrer.",
    },
    "open_pdf_first": {
        "ar": "الرجاء فتح ملف PDF أولاً.",
        "en": "Please open a PDF file first.",
        "fr": "Veuillez d'abord ouvrir un fichier PDF.",
    },
    "open_word_first": {
        "ar": "الرجاء فتح ملف Word أولاً.",
        "en": "Please open a Word file first.",
        "fr": "Veuillez d'abord ouvrir un fichier Word.",
    },
    "about": {
        "ar": "حول",
        "en": "About",
        "fr": "À propos",
    },
    "about_dev": {
        "ar": "حول المطور",
        "en": "About Developer",
        "fr": "À propos du développeur",
    },
    "dev_info": {
        "ar": "المطور: فؤاد بوختوطة\nمطور واجهات أمامية (Front-End)\nشهادة ماستر في قانون العقوبات والعلوم الجنائية\n\nالبريد: boukafouad4@gmail.com\nالهاتف: +213-95-76-11-73\n\nرابط المعرض:",
        "en": "Developer: Fouad Boukhtouta\nFront-End Web Developer\nMaster's in Penal Law and Criminal Sciences\n\nEmail: boukafouad4@gmail.com\nPhone: +213-95-76-11-73\n\nPortfolio link:",
        "fr": "Développeur: Fouad Boukhtouta\nDéveloppeur Front-End\nMaster en droit pénal et sciences criminelles\n\nEmail: boukafouad4@gmail.com\nTéléphone: +213-95-76-11-73\n\nLien du portfolio:",
    },
}


class PDFExtractorFrame(wx.Frame):
    def __init__(self):
        super().__init__(
            None,
            title="EasyConverter - PDF / Word Converter",
            size=(950, 700),
        )

        self.current_lang = "en"
        panel = wx.Panel(self)
        panel.SetBackgroundColour("black")

        menubar = wx.MenuBar()
        lang_menu = wx.Menu()
        self.menu_ar = lang_menu.Append(101, "العربية", "")
        self.menu_en = lang_menu.Append(102, "English", "")
        self.menu_fr = lang_menu.Append(103, "Français", "")
        self.lang_menu_item = lang_menu
        menubar.Append(lang_menu, LANGUAGES["lang_menu"]["en"])

        about_menu = wx.Menu()
        self.menu_about_dev = about_menu.Append(201, LANGUAGES["about_dev"]["en"], "")
        menubar.Append(about_menu, LANGUAGES["about"]["en"])
        self.SetMenuBar(menubar)

        self.title = wx.StaticText(panel, label="EasyConverter")
        self.title.SetForegroundColour("white")

        self.btn_open = wx.Button(panel, label="Open PDF")
        self.btn_open.SetBackgroundColour("blue")
        self.btn_open.SetForegroundColour("white")

        self.btn_open_word = wx.Button(panel, label="Open Word")
        self.btn_open_word.SetBackgroundColour("purple")
        self.btn_open_word.SetForegroundColour("white")

        self.btn_convert_word = wx.Button(panel, label="PDF to Word")
        self.btn_convert_word.SetBackgroundColour("green")
        self.btn_convert_word.SetForegroundColour("white")

        self.btn_convert_pdf = wx.Button(panel, label="Word to PDF")
        self.btn_convert_pdf.SetBackgroundColour("red")
        self.btn_convert_pdf.SetForegroundColour("white")

        self.btn_clear = wx.Button(panel, label="Clear")
        self.btn_clear.SetBackgroundColour("grey")
        self.btn_clear.SetForegroundColour("white")

        self.font_spin = wx.SpinCtrl(panel, value="12", min=8, max=48, size=(70, -1))
        self.font_spin.SetBackgroundColour("white")

        self.text_ctrl = wx.TextCtrl(
            panel,
            style=wx.TE_MULTILINE | wx.TE_RICH2 | wx.TE_WORDWRAP,
        )

        self.text_ctrl.SetBackgroundColour("black")
        self.text_ctrl.SetForegroundColour("white")
        default_attr = wx.TextAttr()
        default_attr.SetTextColour(wx.Colour("white"))
        default_attr.SetBackgroundColour(wx.Colour("black"))
        self.text_ctrl.SetDefaultStyle(default_attr)
        self.text_ctrl.SetFont(
            wx.Font(12, wx.FONTFAMILY_DEFAULT, wx.FONTSTYLE_NORMAL, wx.FONTWEIGHT_NORMAL)
        )

        sizer = wx.BoxSizer(wx.VERTICAL)

        btn_sizer = wx.WrapSizer(wx.HORIZONTAL)
        btn_sizer.Add(self.btn_open, 0, wx.ALL, 5)
        btn_sizer.Add(self.btn_open_word, 0, wx.ALL, 5)
        btn_sizer.Add(self.btn_convert_word, 0, wx.ALL, 5)
        btn_sizer.Add(self.btn_convert_pdf, 0, wx.ALL, 5)
        btn_sizer.Add(self.btn_clear, 0, wx.ALL, 5)

        font_sizer = wx.BoxSizer(wx.HORIZONTAL)
        self.font_label = wx.StaticText(panel, label="Font Size:")
        self.font_label.SetForegroundColour("white")
        font_sizer.Add(self.font_label, 0, wx.ALL | wx.ALIGN_CENTER_VERTICAL, 5)
        font_sizer.Add(self.font_spin, 0, wx.ALL | wx.ALIGN_CENTER_VERTICAL, 5)

        sizer.Add(self.title, 0, wx.ALL | wx.CENTER, 10)
        sizer.Add(btn_sizer, 0, wx.ALL | wx.CENTER, 10)
        sizer.Add(font_sizer, 0, wx.ALL | wx.CENTER, 5)
        sizer.Add(self.text_ctrl, 1, wx.ALL | wx.EXPAND, 10)

        panel.SetSizer(sizer)

        self.current_pdf_path = None
        self.doc = None

        self.btn_open.Bind(wx.EVT_BUTTON, self.open_pdf)
        self.btn_open_word.Bind(wx.EVT_BUTTON, self.open_word)
        self.btn_convert_word.Bind(wx.EVT_BUTTON, self.convert_to_word)
        self.btn_convert_pdf.Bind(wx.EVT_BUTTON, self.convert_to_pdf)
        self.btn_clear.Bind(wx.EVT_BUTTON, self.clear_text)
        self.font_spin.Bind(wx.EVT_SPINCTRL, self.change_font_size)

        self.Bind(wx.EVT_MENU, lambda e: self.set_language("ar"), id=101)
        self.Bind(wx.EVT_MENU, lambda e: self.set_language("en"), id=102)
        self.Bind(wx.EVT_MENU, lambda e: self.set_language("fr"), id=103)
        self.Bind(wx.EVT_MENU, lambda e: self.about_developer(), id=201)

    def set_language(self, lang):
        self.current_lang = lang
        self.SetTitle(LANGUAGES["title"][lang])
        self.btn_open.SetLabel(LANGUAGES["open_pdf"][lang])
        self.btn_open_word.SetLabel(LANGUAGES["open_word"][lang])
        self.btn_convert_word.SetLabel(LANGUAGES["pdf_to_word"][lang])
        self.btn_convert_pdf.SetLabel(LANGUAGES["word_to_pdf"][lang])
        self.btn_clear.SetLabel(LANGUAGES["clear"][lang])
        self.font_label.SetLabel(LANGUAGES["font_size"][lang])
        self.title.SetLabel("EasyConverter")
        mb = self.GetMenuBar()
        mb.SetLabel(0, LANGUAGES["lang_menu"][lang])
        mb.SetLabel(1, LANGUAGES["about"][lang])
        mb.SetLabel(self.menu_about_dev.GetId(), LANGUAGES["about_dev"][lang])

    def about_developer(self):
        info = LANGUAGES["dev_info"][self.current_lang]
        url = "https://fouadddiv.github.io/porte/index.html"
        wx.MessageBox(
            f"{info}\n{url}",
            LANGUAGES["about_dev"][self.current_lang],
            wx.OK | wx.ICON_INFORMATION,
        )

    def _(self, key):
        return LANGUAGES.get(key, {}).get(self.current_lang, key)

    def clear_text(self, event):
        self.text_ctrl.Clear()
        self.current_pdf_path = None
        self.doc = None

    def set_text_white(self):
        text = self.text_ctrl.GetValue()
        if not text:
            return
        pos = 0
        for line in text.splitlines(True):
            attr = wx.TextAttr(wx.Colour("white"), wx.Colour("black"))
            direction = detect_direction(line.strip())
            if direction == "rtl":
                attr.SetAlignment(wx.TEXT_ALIGNMENT_RIGHT)
            else:
                attr.SetAlignment(wx.TEXT_ALIGNMENT_LEFT)
            self.text_ctrl.SetStyle(pos, pos + len(line), attr)
            pos += len(line)

    def change_font_size(self, event):
        size = self.font_spin.GetValue()
        font = wx.Font(
            size, wx.FONTFAMILY_DEFAULT, wx.FONTSTYLE_NORMAL, wx.FONTWEIGHT_NORMAL
        )
        self.text_ctrl.SetFont(font)
        self.set_text_white()

    def open_pdf(self, event):
        with wx.FileDialog(
            self,
            LANGUAGES["choose_pdf"][self.current_lang],
            wildcard="PDF files (*.pdf)|*.pdf",
            style=wx.FD_OPEN | wx.FD_FILE_MUST_EXIST,
        ) as dialog:
            if dialog.ShowModal() == wx.ID_CANCEL:
                return
            pdf_path = dialog.GetPath()
            try:
                text = pdf_to_text(pdf_path)
                self.text_ctrl.SetValue(text)
                self.set_text_white()
                self.current_pdf_path = pdf_path
                self.doc = None
            except Exception as e:
                wx.MessageBox(
                    str(e),
                    LANGUAGES["error"][self.current_lang],
                    wx.OK | wx.ICON_ERROR,
                )

    def open_word(self, event):
        with wx.FileDialog(
            self,
            LANGUAGES["choose_word"][self.current_lang],
            wildcard="Word files (*.docx)|*.docx",
            style=wx.FD_OPEN | wx.FD_FILE_MUST_EXIST,
        ) as dialog:
            if dialog.ShowModal() == wx.ID_CANCEL:
                return
            word_path = dialog.GetPath()
            try:
                doc = Document(word_path)
                text = "\n".join(p.text for p in doc.paragraphs)
                self.text_ctrl.SetValue(text)
                self.set_text_white()
                self.current_pdf_path = word_path
                self.doc = doc
                wx.MessageBox(
                    LANGUAGES["word_loaded"][self.current_lang],
                    LANGUAGES["success"][self.current_lang],
                    wx.OK | wx.ICON_INFORMATION,
                )
            except Exception as e:
                wx.MessageBox(
                    str(e),
                    LANGUAGES["error"][self.current_lang],
                    wx.OK | wx.ICON_ERROR,
                )

    def convert_to_word(self, event):
        if not self.current_pdf_path or not self.current_pdf_path.lower().endswith(
            ".pdf"
        ):
            wx.MessageBox(
                LANGUAGES["open_pdf_first"][self.current_lang],
                LANGUAGES["warning"][self.current_lang],
                wx.OK | wx.ICON_WARNING,
            )
            return

        default_name = (
            os.path.splitext(os.path.basename(self.current_pdf_path))[0] + ".docx"
        )
        with wx.FileDialog(
            self,
            LANGUAGES["save_word"][self.current_lang],
            defaultFile=default_name,
            wildcard="Word files (*.docx)|*.docx",
            style=wx.FD_SAVE | wx.FD_OVERWRITE_PROMPT,
        ) as dialog:
            if dialog.ShowModal() == wx.ID_CANCEL:
                return
            word_path = _ensure_extension(dialog.GetPath(), ".docx")
            try:
                pdf_to_docx(self.current_pdf_path, word_path)
                wx.MessageBox(
                    LANGUAGES["word_saved"][self.current_lang].format(word_path),
                    LANGUAGES["success"][self.current_lang],
                    wx.OK | wx.ICON_INFORMATION,
                )
            except Exception as e:
                wx.MessageBox(
                    str(e),
                    LANGUAGES["error"][self.current_lang],
                    wx.OK | wx.ICON_ERROR,
                )

    def convert_to_pdf(self, event):
        if not self.current_pdf_path or not self.current_pdf_path.lower().endswith(
            ".docx"
        ):
            wx.MessageBox(
                LANGUAGES["open_word_first"][self.current_lang],
                LANGUAGES["warning"][self.current_lang],
                wx.OK | wx.ICON_WARNING,
            )
            return

        default_name = (
            os.path.splitext(os.path.basename(self.current_pdf_path))[0] + ".pdf"
        )
        with wx.FileDialog(
            self,
            LANGUAGES["save_pdf"][self.current_lang],
            defaultFile=default_name,
            wildcard="PDF files (*.pdf)|*.pdf",
            style=wx.FD_SAVE | wx.FD_OVERWRITE_PROMPT,
        ) as dialog:
            if dialog.ShowModal() == wx.ID_CANCEL:
                return
            pdf_path = _ensure_extension(dialog.GetPath(), ".pdf")
            try:
                docx_to_pdf(self.current_pdf_path, pdf_path)
                wx.MessageBox(
                    LANGUAGES["pdf_saved"][self.current_lang].format(pdf_path),
                    LANGUAGES["success"][self.current_lang],
                    wx.OK | wx.ICON_INFORMATION,
                )
            except Exception as e:
                wx.MessageBox(
                    str(e),
                    LANGUAGES["error"][self.current_lang],
                    wx.OK | wx.ICON_ERROR,
                )

app = wx.App()
frame = PDFExtractorFrame()
frame.Show()
app.MainLoop()
