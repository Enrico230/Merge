import os, re, sys, time, shutil, tempfile, traceback, ctypes

WORD  = {".docx", ".doc", ".docm", ".rtf", ".odt", ".txt"}
PDF   = {".pdf"}
EXCEL = {".xlsx", ".xls", ".xlsm", ".xlsb", ".csv", ".ods"}
PPT   = {".pptx", ".ppt", ".pptm", ".ppsx", ".pps", ".odp"}
NOME_LNK = "Merge.lnk"
VECCHIO_LNK = "Unisci in DOCX.lnk"

PAGE_SETUP_ATTRS = (
    "Orientation",
    "PageWidth",
    "PageHeight",
    "TopMargin",
    "BottomMargin",
    "LeftMargin",
    "RightMargin",
    "Gutter",
    "GutterPos",
    "HeaderDistance",
    "FooterDistance",
    "MirrorMargins",
    "VerticalAlignment",
    "DifferentFirstPageHeaderFooter",
)
BREAK_PER_SECTION_START = {
    0: 3,  # wdSectionContinuous -> wdSectionBreakContinuous
    2: 2,  # wdSectionNewPage -> wdSectionBreakNextPage
    3: 4,  # wdSectionEvenPage -> wdSectionBreakEvenPage
    4: 5,  # wdSectionOddPage -> wdSectionBreakOddPage
}


def msg(testo, flag=0x40):
    ctypes.windll.user32.MessageBoxW(0, testo, "Merge", flag)


def chiave(p):
    return [int(t) if t.isdigit() else t.lower()
            for t in re.split(r"(\d+)", os.path.basename(p))]


def riprova(f, n=6):
    for i in range(n):
        try:
            return f()
        except Exception:
            if i == n - 1:
                raise
            time.sleep(0.5)


def fine(doc):
    r = doc.Content
    r.Collapse(0)  # wdCollapseEnd
    return r


def leggi_page_setup(ps):
    return {attr: getattr(ps, attr) for attr in PAGE_SETUP_ATTRS}


def applica_page_setup(dati, ps):
    """Applica orientamento, formato pagina e margini evitando errori di incastro."""
    # Azzeramento prudente solo se serve cambiare dimensione pagina senza conflitti coi margini
    for attr in ("Orientation", "PageWidth", "PageHeight"):
        val = dati.get(attr)
        if val is None or (isinstance(val, (int, float)) and abs(val) >= 999999):
            continue
        try:
            setattr(ps, attr, val)
        except Exception:
            for margin in ("TopMargin", "BottomMargin", "LeftMargin", "RightMargin", "Gutter"):
                try:
                    setattr(ps, margin, 0)
                except Exception:
                    pass
            try:
                setattr(ps, attr, val)
            except Exception:
                pass

    for attr in PAGE_SETUP_ATTRS:
        if attr in ("Orientation", "PageWidth", "PageHeight"):
            continue
        val = dati.get(attr)
        if val is None or (isinstance(val, (int, float)) and abs(val) >= 999999):
            continue
        try:
            setattr(ps, attr, val)
        except Exception:
            pass


def hf_vuoto(hf):
    if not hf.Exists:
        return True
    r = hf.Range
    return (
        r.Text in ("", "\r")
        and r.InlineShapes.Count == 0
        and hf.Shapes.Count == 0
        and r.Tables.Count == 0
    )


def scollega_e_pulisci_hf(sec):
    """Scollega intestazioni e piè di pagina dalla sezione precedente e li svuota."""
    for idx in (1, 2, 3):  # Primary, FirstPage, EvenPages
        for coll in (sec.Headers, sec.Footers):
            hf = coll(idx)
            if not hf.Exists:
                continue
            try:
                hf.LinkToPrevious = False
            except Exception:
                pass
            r = hf.Range
            if r.Text not in ("", "\r") or r.InlineShapes.Count > 0 or hf.Shapes.Count > 0 or r.Tables.Count > 0:
                for _ in range(hf.Shapes.Count):
                    hf.Shapes(1).Delete()
                r.Text = ""


def copia_hf(src_hf, dst_hf):
    if hf_vuoto(src_hf):
        return
    try:
        dst_hf.LinkToPrevious = False
    except Exception:
        pass
    dst_range = dst_hf.Range
    src_range = src_hf.Range
    dst_range.FormattedText = src_range.FormattedText


def nuova_sezione(doc, break_type=2, default_ps=None):
    r_fine = fine(doc)
    r_fine.InsertBreak(break_type)
    sec = doc.Sections(doc.Sections.Count)
    scollega_e_pulisci_hf(sec)
    if default_ps is not None:
        applica_page_setup(default_ps, sec.PageSetup)
    if break_type == 2:
        try:
            sec.PageSetup.SectionStart = 2  # wdSectionNewPage
        except Exception:
            pass
    return sec


def copia_layout_e_hf(src_sec, dst_sec, sezioni_senza_pari_dispari, forza_nuova_pagina=False):
    ps_data = leggi_page_setup(src_sec.PageSetup)
    applica_page_setup(ps_data, dst_sec.PageSetup)
    if forza_nuova_pagina:
        try:
            dst_sec.PageSetup.SectionStart = 2  # wdSectionNewPage
        except Exception:
            pass
    try:
        cols = src_sec.PageSetup.TextColumns.Count
        if cols > 1:
            dst_sec.PageSetup.TextColumns.SetCount(cols)
    except Exception:
        pass
    usa_pari_dispari = bool(src_sec.PageSetup.OddAndEvenPagesHeaderFooter)
    if usa_pari_dispari:
        dst_sec.PageSetup.OddAndEvenPagesHeaderFooter = True
    else:
        sezioni_senza_pari_dispari.add(dst_sec.Index)
    for idx in (1, 2, 3):
        copia_hf(src_sec.Headers(idx), dst_sec.Headers(idx))
        copia_hf(src_sec.Footers(idx), dst_sec.Footers(idx))
    return usa_pari_dispari


def incolla_formattato(src_range, dst_range):
    def _copia():
        src_range.Copy()
        time.sleep(0.05)

    riprova(_copia)
    riprova(lambda: dst_range.PasteAndFormat(16))  # wdFormatOriginalFormatting


def da_word(word, doc, path, primo, sezioni_senza_pari_dispari, stato):
    """Copia un file Word/testo preservando stili originali, impaginazione, piè di pagina e salto pagina."""
    stato[0] = "open_word"
    src = word.Documents.Open(path, ConfirmConversions=False, ReadOnly=True, Visible=False)
    usa_pari_dispari = False
    try:
        tot = src.Sections.Count
        for i in range(1, tot + 1):
            stato[0] = f"word_sec_{i}"
            src_sec = src.Sections(i)
            if primo and i == 1:
                dst_sec = doc.Sections(1)
            else:
                break_type = 2 if i == 1 else BREAK_PER_SECTION_START.get(src_sec.PageSetup.SectionStart, 2)
                dst_sec = nuova_sezione(doc, break_type)

            if copia_layout_e_hf(src_sec, dst_sec, sezioni_senza_pari_dispari, forza_nuova_pagina=(not primo and i == 1)):
                usa_pari_dispari = True

            r = src_sec.Range.Duplicate
            if i < tot:
                r.End = r.End - 1
            if r.End > r.Start:
                stato[0] = f"word_paste_{i}"
                if primo and i == 1:
                    try:
                        doc.CopyStylesFromTemplate(path)
                    except Exception:
                        pass
                    dst_range = doc.Content
                    dst_range.Collapse(1)  # wdCollapseStart
                else:
                    dst_range = fine(doc)
                incolla_formattato(r, dst_range)
        return usa_pari_dispari
    finally:
        src.Close(False)


def da_pdf(word, doc, path, primo, sezioni_senza_pari_dispari, stato):
    """Apre un PDF in Word e ne copia contenuto, impaginazione e piè di pagina."""
    stato[0] = "open_pdf"
    src = word.Documents.Open(path, ConfirmConversions=False, ReadOnly=True, Visible=False)
    usa_pari_dispari = False
    try:
        tot = src.Sections.Count
        for i in range(1, tot + 1):
            stato[0] = f"pdf_sec_{i}"
            src_sec = src.Sections(i)
            if primo and i == 1:
                dst_sec = doc.Sections(1)
            else:
                break_type = 2 if i == 1 else BREAK_PER_SECTION_START.get(src_sec.PageSetup.SectionStart, 2)
                dst_sec = nuova_sezione(doc, break_type)

            if copia_layout_e_hf(src_sec, dst_sec, sezioni_senza_pari_dispari, forza_nuova_pagina=(not primo and i == 1)):
                usa_pari_dispari = True

            r = src_sec.Range.Duplicate
            if i < tot:
                r.End = r.End - 1
            if r.End > r.Start:
                dst_range = doc.Content if (primo and i == 1) else fine(doc)
                dst_range.FormattedText = r.FormattedText
        return usa_pari_dispari
    finally:
        src.Close(False)


def da_excel(xl, doc, path, primo, default_ps, sezioni_senza_pari_dispari, stato):
    stato[0] = "open_excel"
    wb = xl.Workbooks.Open(path, ReadOnly=True)
    inserito = False
    try:
        for ws in wb.Worksheets:
            if ws.Visible != -1:
                continue
            ur = ws.UsedRange
            if xl.WorksheetFunction.CountA(ur) == 0:
                continue
            if not inserito:
                sec = doc.Sections(1) if primo else nuova_sezione(doc, 2, default_ps)
                sezioni_senza_pari_dispari.add(sec.Index)
                inserito = True
            stato[0] = f"excel_{ws.Name}"
            r = fine(doc)
            r.Text = ws.Name + "\r"
            r.Style = doc.Styles(-3)  # Titolo 2
            incolla_formattato(ur, fine(doc))
            fine(doc).InsertParagraphAfter()
        xl.CutCopyMode = False
        return inserito
    finally:
        wb.Close(False)


def da_ppt(pp, doc, path, tmp, primo, default_ps, sezioni_senza_pari_dispari, stato):
    stato[0] = "open_ppt"
    pres = pp.Presentations.Open(path, ReadOnly=True, Untitled=False, WithWindow=False)
    try:
        cart = tempfile.mkdtemp(dir=tmp)
        w = 1600
        h = int(w * pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth)
        pres.Export(cart, "PNG", w, h)
        immagini = sorted((f for f in os.listdir(cart) if f.lower().endswith(".png")),
                          key=lambda f: int(re.sub(r"\D", "", f) or 0))
        if not immagini:
            return False
        stato[0] = "insert_ppt"
        sec = doc.Sections(1) if primo else nuova_sezione(doc, 2, default_ps)
        sezioni_senza_pari_dispari.add(sec.Index)
        ps = sec.PageSetup
        largh = ps.PageWidth - ps.LeftMargin - ps.RightMargin
        for f in immagini:
            pic = doc.InlineShapes.AddPicture(os.path.join(cart, f), False, True, fine(doc))
            pic.LockAspectRatio = True
            if pic.Width > largh:
                pic.Width = largh
            fine(doc).InsertParagraphAfter()
        return True
    finally:
        pres.Close()


def com_disconnesso(err):
    return bool(getattr(err, "args", None) and err.args[0] == -2147417848)


def apri_base_da_file(word, path, tmp, sezioni_senza_pari_dispari):
    """Apre una copia temporanea del primo .docx/.docm per mantenerne intatti tema, stili e impaginazione."""
    ext = os.path.splitext(path)[1].lower()
    copia = os.path.join(tmp, "base" + ext)
    shutil.copyfile(path, copia)
    doc = word.Documents.Open(copia, ConfirmConversions=False, ReadOnly=False, Visible=False)
    usa_pari_dispari = False
    for sec in doc.Sections:
        if sec.PageSetup.OddAndEvenPagesHeaderFooter:
            usa_pari_dispari = True
        else:
            sezioni_senza_pari_dispari.add(sec.Index)
    return doc, usa_pari_dispari


def categoria_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in WORD:
        return "word"
    if ext in PDF:
        return "pdf"
    if ext in EXCEL:
        return "excel"
    if ext in PPT:
        return "ppt"
    return None


def salva_risultato(tmp_out, out):
    if os.path.exists(out):
        os.remove(out)
    shutil.move(tmp_out, out)


def unisci_pdf(files):
    from pypdf import PdfReader, PdfWriter

    tmp = tempfile.mkdtemp(prefix="unisci_pdf_")
    writer = PdfWriter()
    handles = []
    errori = []
    uniti = 0
    try:
        for p in files:
            if categoria_file(p) != "pdf":
                errori.append(f"{os.path.basename(p)}: formato non supportato")
                continue
            try:
                f = open(p, "rb")
                handles.append(f)
                reader = PdfReader(f)
                if reader.is_encrypted and not reader.decrypt(""):
                    raise ValueError("PDF protetto da password")
                writer.append(reader)
                uniti += 1
            except Exception as e:
                errori.append(f"{os.path.basename(p)}: {e}")

        if uniti == 0:
            raise RuntimeError("Nessun file elaborato con successo.")

        tmp_out = os.path.join(tmp, "merge.pdf")
        with open(tmp_out, "wb") as out_f:
            writer.write(out_f)

        for f in handles:
            try:
                f.close()
            except Exception:
                pass
        handles.clear()

        out = os.path.join(os.path.dirname(files[0]), "merge.pdf")
        salva_risultato(tmp_out, out)
        return out, errori
    finally:
        for f in handles:
            try:
                f.close()
            except Exception:
                pass
        shutil.rmtree(tmp, ignore_errors=True)


def _clona_design_ppt(dst_pres, src_pres, before, n):
    """Preserva il tema/design originale delle slide inserite quando possibile."""
    cache = {}
    for idx in range(1, n + 1):
        try:
            src_design = src_pres.Slides(idx).Design
            key = src_design.SlideMaster.Name or src_design.Name or str(idx)
            if key not in cache:
                cache[key] = dst_pres.Designs.Clone(src_design)
            dst_pres.Slides(before + idx).Design = cache[key]
        except Exception:
            pass


def unisci_ppt(files):
    import win32com.client as win32

    tmp = tempfile.mkdtemp(prefix="unisci_ppt_")
    pp = win32.DispatchEx("PowerPoint.Application")
    try:
        pp.DisplayAlerts = 1  # ppAlertsNone
    except Exception:
        pass
    dst_pres = None
    errori = []
    uniti = 0
    tmp_out = os.path.join(tmp, "merge.pptx")
    try:
        for idx_file, p in enumerate(files):
            if categoria_file(p) != "ppt":
                errori.append(f"{os.path.basename(p)}: formato non supportato")
                continue
            ext = os.path.splitext(p)[1].lower()
            try:
                if dst_pres is None:
                    copia = os.path.join(tmp, f"base_{idx_file}{ext}")
                    shutil.copyfile(p, copia)
                    dst_pres = pp.Presentations.Open(
                        copia, ReadOnly=False, Untitled=False, WithWindow=False
                    )
                    uniti += 1
                    continue

                src_pres = pp.Presentations.Open(
                    p, ReadOnly=True, Untitled=False, WithWindow=False
                )
                try:
                    before = dst_pres.Slides.Count
                    src_path = p
                    try:
                        n = dst_pres.Slides.InsertFromFile(src_path, before)
                    except Exception:
                        src_tmp = os.path.join(tmp, f"conv_{idx_file}.pptx")
                        src_pres.SaveAs(src_tmp, 24)
                        n = dst_pres.Slides.InsertFromFile(src_tmp, before)
                    if n > 0:
                        _clona_design_ppt(dst_pres, src_pres, before, n)
                    uniti += 1
                finally:
                    src_pres.Close()
            except Exception as e:
                errori.append(f"{os.path.basename(p)}: {e}")

        if dst_pres is None or uniti == 0:
            raise RuntimeError("Nessun file elaborato con successo.")

        dst_pres.SaveAs(tmp_out, 24)  # ppSaveAsOpenXMLPresentation
        dst_pres.Close()
        dst_pres = None

        out = os.path.join(os.path.dirname(files[0]), "merge.pptx")
        salva_risultato(tmp_out, out)
        return out, errori
    finally:
        if dst_pres is not None:
            try:
                dst_pres.Close()
            except Exception:
                pass
        try:
            pp.Quit()
        except Exception:
            pass
        shutil.rmtree(tmp, ignore_errors=True)


def _foglio_ha_contenuto(xl, ws):
    if xl.WorksheetFunction.CountA(ws.UsedRange) > 0:
        return True
    try:
        if ws.Shapes.Count > 0 or ws.ChartObjects().Count > 0:
            return True
    except Exception:
        pass
    return False


def unisci_excel(files):
    import win32com.client as win32

    tmp = tempfile.mkdtemp(prefix="unisci_xl_")
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    dst_wb = xl.Workbooks.Add()
    tmp_names = []
    for idx in range(1, dst_wb.Sheets.Count + 1):
        nome_tmp = f"__tmp_init_{idx}__"
        dst_wb.Sheets(idx).Name = nome_tmp
        tmp_names.append(nome_tmp)

    errori = []
    fogli_copiati = 0
    tmp_out = os.path.join(tmp, "merge.xlsx")
    try:
        for p in files:
            if categoria_file(p) != "excel":
                errori.append(f"{os.path.basename(p)}: formato non supportato")
                continue
            try:
                wb = xl.Workbooks.Open(p, ReadOnly=True)
                try:
                    for idx in range(1, wb.Worksheets.Count + 1):
                        ws = wb.Worksheets(idx)
                        if ws.Visible != -1:
                            continue
                        if not _foglio_ha_contenuto(xl, ws):
                            continue
                        ws.Copy(None, dst_wb.Sheets(dst_wb.Sheets.Count))
                        fogli_copiati += 1
                finally:
                    wb.Close(False)
            except Exception as e:
                errori.append(f"{os.path.basename(p)}: {e}")

        if fogli_copiati == 0:
            raise RuntimeError("Nessun file elaborato con successo.")

        for nome_tmp in tmp_names:
            if dst_wb.Sheets.Count > 1:
                dst_wb.Sheets(nome_tmp).Delete()

        dst_wb.SaveAs(tmp_out, FileFormat=51)  # xlOpenXMLWorkbook
        dst_wb.Close(False)
        dst_wb = None

        out = os.path.join(os.path.dirname(files[0]), "merge.xlsx")
        salva_risultato(tmp_out, out)
        return out, errori
    finally:
        if dst_wb is not None:
            try:
                dst_wb.Close(False)
            except Exception:
                pass
        try:
            xl.Quit()
        except Exception:
            pass
        shutil.rmtree(tmp, ignore_errors=True)


def unisci_word_e_misti(files):
    import win32com.client as win32
    tmp = tempfile.mkdtemp(prefix="unisci_")
    app = {}
    errori = []
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    word.ScreenUpdating = False
    tmp_doc = word.Documents.Add()
    default_ps = leggi_page_setup(tmp_doc.Sections(1).PageSetup)
    tmp_doc.Close(False)
    doc = None
    sezioni_senza_pari_dispari = set()
    usa_pari_dispari = False
    primo = True
    try:
        for p in files:
            ext = os.path.splitext(p)[1].lower()
            stato = ["inizio"]
            try:
                if primo and ext in {".docx", ".docm"}:
                    stato[0] = "open_base_docx"
                    doc, upd = apri_base_da_file(word, p, tmp, sezioni_senza_pari_dispari)
                    usa_pari_dispari = usa_pari_dispari or upd
                    primo = False
                    continue

                if doc is None:
                    doc = word.Documents.Add()

                if ext in WORD:
                    if da_word(word, doc, p, primo, sezioni_senza_pari_dispari, stato):
                        usa_pari_dispari = True
                    primo = False
                elif ext in PDF:
                    if da_pdf(word, doc, p, primo, sezioni_senza_pari_dispari, stato):
                        usa_pari_dispari = True
                    primo = False
                elif ext in EXCEL:
                    if "xl" not in app:
                        app["xl"] = win32.DispatchEx("Excel.Application")
                        app["xl"].Visible = False
                        app["xl"].DisplayAlerts = False
                    if da_excel(app["xl"], doc, p, primo, default_ps, sezioni_senza_pari_dispari, stato):
                        primo = False
                elif ext in PPT:
                    if "pp" not in app:
                        app["pp"] = win32.DispatchEx("PowerPoint.Application")
                    if da_ppt(app["pp"], doc, p, tmp, primo, default_ps, sezioni_senza_pari_dispari, stato):
                        primo = False
                else:
                    raise ValueError("formato non supportato")
            except Exception as e:
                if com_disconnesso(e):
                    raise RuntimeError(f"Word si è disconnesso su '{os.path.basename(p)}' (fase: {stato[0]}): {e}") from e
                errori.append(f"{os.path.basename(p)}: {e}")

        if doc is None:
            raise RuntimeError("Nessun file elaborato con successo.")

        # Se un file ha abilitato intestazioni/piè di pagina pari-dispari a livello documento,
        # replica quelli primari sulle pagine pari delle sezioni che non li differenziano.
        if usa_pari_dispari:
            for idx_sec in sezioni_senza_pari_dispari:
                sec = doc.Sections(idx_sec)
                copia_hf(sec.Headers(1), sec.Headers(3))
                copia_hf(sec.Footers(1), sec.Footers(3))

        base = os.path.dirname(files[0])
        out = os.path.join(base, "merge.docx")
        if os.path.exists(out):
            os.remove(out)
        doc.SaveAs2(out, FileFormat=16)
        return out, errori
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass
        for a in app.values():
            try:
                a.Quit()
            except Exception:
                pass
        shutil.rmtree(tmp, ignore_errors=True)


def unisci(files):
    files = sorted(files, key=chiave)
    categorie = {c for c in (categoria_file(p) for p in files) if c is not None}
    if not categorie:
        raise RuntimeError("Nessun file elaborato con successo.")
    if categorie == {"pdf"}:
        return unisci_pdf(files)
    if categorie == {"ppt"}:
        return unisci_ppt(files)
    if categorie == {"excel"}:
        return unisci_excel(files)
    return unisci_word_e_misti(files)


def installa():
    import win32com.client as win32
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    cartella_sendto = os.path.join(os.environ["APPDATA"], r"Microsoft\Windows\SendTo")
    vecchio = os.path.join(cartella_sendto, VECCHIO_LNK)
    if os.path.exists(vecchio):
        os.remove(vecchio)
    sendto = os.path.join(cartella_sendto, NOME_LNK)
    sc = win32.Dispatch("WScript.Shell").CreateShortcut(sendto)
    sc.TargetPath = pyw
    sc.Arguments = f'"{os.path.abspath(__file__)}"'
    sc.WorkingDirectory = os.path.dirname(os.path.abspath(__file__))
    sc.IconLocation = r"C:\Windows\System32\imageres.dll,2"
    sc.save()
    print("Installato in:", sendto)


def disinstalla():
    p = os.path.join(os.environ["APPDATA"], r"Microsoft\Windows\SendTo", NOME_LNK)
    if os.path.exists(p):
        os.remove(p)
    print("Rimosso.")


def main():
    args = sys.argv[1:]
    if args and args[0] == "--install":
        return installa()
    if args and args[0] == "--uninstall":
        return disinstalla()
    files = [os.path.abspath(a) for a in args
             if os.path.isfile(a) and not os.path.basename(a).startswith("~$")]
    if not files:
        return
    try:
        out, errori = unisci(files)
        testo = f"Creato:\n{out}"
        if errori:
            testo += "\n\nFile con problemi:\n" + "\n".join(errori)
        msg(testo, 0x30 if errori else 0x40)
        os.startfile(os.path.dirname(out))
    except Exception:
        msg("Errore:\n" + traceback.format_exc(), 0x10)


if __name__ == "__main__":
    main()