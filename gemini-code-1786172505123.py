import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, fill_hex):
    tcPr = cell._element.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._element.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for margin, value in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{margin}')
        node.set(qn('w:w'), str(value))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_cell_border(cell, **kwargs):
    """
    kwargs can be top, bottom, left, right.
    val: 'single', 'double', 'dashed', etc.
    color: hex string e.g. '1A365D'
    sz: size in eighths of a pt
    """
    tcPr = cell._element.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        if border_name in kwargs:
            edge = OxmlElement(f'w:{border_name}')
            for key, val in kwargs[border_name].items():
                edge.set(qn(f'w:{key}'), str(val))
            tcBorders.append(edge)
    tcPr.append(tcBorders)

def create_document():
    doc = Document()

    # Set page margins (2.5 cm = ~0.984 in)
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.98)
        section.bottom_margin = Inches(0.98)
        section.left_margin = Inches(0.98)
        section.right_margin = Inches(0.98)

    # Styling helper variables
    COLOR_NAVY = RGBColor(0x1A, 0x36, 0x5D)
    COLOR_GOLD = RGBColor(0xB8, 0x86, 0x0B)
    COLOR_BODY = RGBColor(0x2D, 0x37, 0x48)
    HEX_NAVY = "1A365D"
    HEX_GOLD = "B8860B"
    HEX_LIGHT_BG = "F0F4F8"
    HEX_BORDER = "CBD5E0"

    # Set Base Normal Style Font
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Georgia'
    normal_style.font.size = Pt(10.5)
    normal_style.font.color.rgb = COLOR_BODY
    normal_style.paragraph_format.line_spacing = 1.2
    normal_style.paragraph_format.space_after = Pt(6)

    # Document Header Title
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(2)
    title_run = title_p.add_run("SCHEDA TECNICA DI MONUMENTO")
    title_run.font.name = 'Calibri'
    title_run.font.size = Pt(11)
    title_run.font.bold = True
    title_run.font.color.rgb = COLOR_GOLD

    main_title = doc.add_paragraph()
    main_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    main_title.paragraph_format.space_after = Pt(18)
    mt_run = main_title.add_run("CASTEL DEL MONTE")
    mt_run.font.name = 'Calibri'
    mt_run.font.size = Pt(26)
    mt_run.font.bold = True
    mt_run.font.color.rgb = COLOR_NAVY

    # --- TABELLA SINTETICA / DATI IDENTIFICATIVI ---
    table = doc.add_table(rows=5, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # Widths
    col_widths = [Inches(2.0), Inches(4.5)]
    
    table_data = [
        ("Parametro", "Dettaglio Tecnico"),
        ("Periodo di Fondazione", "Circa 1240 d.C. (prima citazione documentale: 29 gennaio 1240)"),
        ("Committente / Ideatore", "Federico II di Svevia (Imperatore del Sacro Romano Impero e Re di Sicilia)"),
        ("Ubicazione", "Comune di Andria (BAT), Puglia, Italia (Altopiano delle Murge, 540 m s.l.m.)"),
        ("Patrimonio UNESCO", "Sì, iscritto nella Lista del Patrimonio Mondiale nel 1996 (Criteri i, ii, iii)")
    ]

    for row_idx, row in enumerate(table.rows):
        # Prevent split
        trPr = row._element.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

        p_key, p_val = table_data[row_idx]
        
        # Cell 0
        cell_0 = row.cells[0]
        cell_0.width = col_widths[0]
        cell_0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p0 = cell_0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p0.paragraph_format.line_spacing = 1.1
        r0 = p0.add_run(p_key)
        r0.font.name = 'Calibri'
        r0.font.size = Pt(10)
        
        # Cell 1
        cell_1 = row.cells[1]
        cell_1.width = col_widths[1]
        cell_1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p1 = cell_1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.line_spacing = 1.1
        r1 = p1.add_run(p_val)
        r1.font.name = 'Calibri'
        r1.font.size = Pt(10)

        set_cell_margins(cell_0, top=120, bottom=120, left=150, right=150)
        set_cell_margins(cell_1, top=120, bottom=120, left=150, right=150)

        if row_idx == 0:
            set_cell_background(cell_0, HEX_NAVY)
            set_cell_background(cell_1, HEX_NAVY)
            r0.font.bold = True
            r0.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            r1.font.bold = True
            r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        else:
            bg_color = HEX_LIGHT_BG if row_idx % 2 == 1 else "FFFFFF"
            set_cell_background(cell_0, bg_color)
            set_cell_background(cell_1, bg_color)
            r0.font.bold = True
            r0.font.color.rgb = COLOR_NAVY
            r1.font.color.rgb = COLOR_BODY
            
            # Subtle borders
            border_kwargs = {'bottom': {'val': 'single', 'sz': '4', 'color': HEX_BORDER}}
            set_cell_border(cell_0, **border_kwargs)
            set_cell_border(cell_1, **border_kwargs)

    doc.add_paragraph() # Spacer

    # Section Helper
    def add_section_header(text):
        h = doc.add_paragraph()
        h.paragraph_format.space_before = Pt(16)
        h.paragraph_format.space_after = Pt(6)
        h.paragraph_format.keep_with_next = True
        run = h.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.color.rgb = COLOR_NAVY
        
        # Add bottom border accent under header via XML paragraph border
        pPr = h._element.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="{HEX_GOLD}"/></w:pBdr>')
        pPr.append(pBdr)
        return h

    # --- 1. INTRODUZIONE AL MONUMENTO E CONTESTO STORICO ---
    add_section_header("1. Introduzione e Contesto Storico")

    p = doc.add_paragraph(
        "Castel del Monte costituisce un capolavoro unico dell'architettura medievale, eretto nel XIII secolo "
        "per volontà dell'Imperatore Federico II di Svevia (1194–1250). Denominato dai contemporanei Stupor Mundi "
        "per la sua sconfinata cultura, visione politica e profondo interesse per la scienza e le arti, Federico II "
        "concepì il castello come sintesi espressiva della propria concezione imperiale e dell'incontro tra le culture "
        "occidentale, islamica e classica."
    )
    
    p = doc.add_paragraph(
        "La costruzione del castello è documentata storicamente a partire dal 29 gennaio 1240, data di una celebre lettera "
        "inviata dall'imperatore da Gubbio a Riccardo da Montefusco, giustiziere di Capitanata. In essa si ordinava di predisporre "
        "i materiali edilizi necessari per la realizzazione di una struttura di servizio (attribuita alla chiesa o alla rocca) "
        "presso Sanctam Mariam de Monte. La struttura sorse su un rilievo roccioso della catena delle Murge, a 540 metri d'altezza, "
        "in una posizione dominante con ampia visuale sul territorio circostante e sul Mare Adriatico."
    )

    p = doc.add_paragraph(
        "A differenza delle tradizionali fortificazioni dell'epoca, Castel del Monte si distingue per l'assenza di elementi "
        "difensivi essenziali: non possiede un fossato, non è dotato di ponte levatoio, non presenta feritoie strette per arceri "
        "né scuderie idonee ad ospitare guarnigioni militari. La storiografia moderna concorda pertanto nel considerarlo "
        "un complesso di rappresentanza, una residenza di caccia (attività amata da Federico II, autore del trattato De arte venandi cum avibus), "
        "nonché un tempio laico dedicato al sapere, alla matematica, all'astronomia e alla celebrazione del potere imperiale."
    )

    # Callout box for UNESCO Status
    callout_table = doc.add_table(rows=1, cols=1)
    callout_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_cell = callout_table.rows[0].cells[0]
    c_cell.width = Inches(6.5)
    set_cell_background(c_cell, "F7FAFC")
    set_cell_margins(c_cell, top=140, bottom=140, left=200, right=200)
    
    # Left border highlight
    set_cell_border(c_cell, left={'val': 'single', 'sz': '24', 'color': HEX_NAVY})
    
    cp = c_cell.paragraphs[0]
    cp.paragraph_format.space_after = Pt(2)
    c_title = cp.add_run("Riconoscimento UNESCO (1996)")
    c_title.font.name = 'Calibri'
    c_title.font.bold = True
    c_title.font.size = Pt(11)
    c_title.font.color.rgb = COLOR_NAVY
    
    cp2 = c_cell.add_paragraph()
    cp2.paragraph_format.space_after = Pt(0)
    cp2.paragraph_format.line_spacing = 1.15
    c_body = cp2.add_run(
        "Nel 1996 Castel del Monte è stato inserito nell'elenco dei Patrimoni dell'Umanità UNESCO. "
        "La motivazione sottolinea il suo valore universale eccezionale come capolavoro di architettura militare e civile "
        "del Medioevo, perfetto connubio tra la rigida precisione matematica della pianta ottagonale, l'armonia formale "
        "e la fusione stilistica tra elementi del gotico cistercense, dell'arte islamica e dell'antichità classica."
    )
    c_body.font.size = Pt(9.5)
    c_body.font.color.rgb = COLOR_BODY

    doc.add_paragraph() # Spacer

    # --- 2. ARCHITETTURA E PIANTA ---
    add_section_header("2. Architettura, Geometria e Pianta")

    p = doc.add_paragraph(
        "L'elemento cardinale di Castel del Monte è il rigoroso simbolismo geometrico incentrato sul numero otto. "
        "La struttura dell'edificio si articola come segue:"
    )

    # Bullet list for Architectural details
    bullets = [
        ("Pianta Ottagonale Esterna:", "Il corpo principale dell'edificio è un prisma a pianta ottagonale perfetta con un perimetro di circa 100 metri."),
        ("Otto Torri Ottagonali:", "Ad ognuno degli otto spigoli esterni s'innesta una torre a pianta anch'essa ottagonale, con un'altezza pari a circa 26 metri."),
        ("Cortile Interno Ottagonale:", "Al centro del monumento si apre un cortile scoperto anch'esso di forma ottagonale, con pareti alte quanto il corpo di fabbrica."),
        ("Articolazione su Due Piani:", "L'edificio si sviluppa su due livelli sovrapposti. Ciascun piano conta 8 sale trapezoidali identiche e comunicanti tra loro, per un totale di 16 sale complessive."),
        ("Coperture delle Sale:", "Ogni sala presenta una copertura articolata: una volta a crociera quadrata al centro, affiancata da due volte a botte a forma di cuneo (trapezoidali) ai lati, sostenute da semicolonne e pilastri finemente lavorati."),
        ("Sistema Idrico e Bagni:", "Nelle torri sono integrati sofisticati impianti igienico-sanitari e cisterne per la raccolta dell'acqua piovana canalizzata dai tetti, testimonianza dell'avanzato comfort abitativo voluto da Federico II.")
    ]

    for b_title, b_desc in bullets:
        bp = doc.add_paragraph(style='List Bullet')
        bp.paragraph_format.space_after = Pt(4)
        bp.paragraph_format.line_spacing = 1.15
        r_bt = bp.add_run(b_title + " ")
        r_bt.font.bold = True
        r_bt.font.color.rgb = COLOR_NAVY
        r_bd = bp.add_run(b_desc)

    p = doc.add_paragraph(
        "L'orientamento solare ed astronomico dell'edificio è studiato nei minimi dettagli: durante i solstizi e gli equinozi, "
        "le ombre proiettate dall'edificio e la luce solare filtrante dalle finestre (bifore al primo piano e una trifora rivolta verso Andria) "
        "creano suggestivi giochi geometrici sulle pareti e sui pavimenti delle sale."
    )

    # --- 3. MATERIALI COSTRUTTIVI ---
    add_section_header("3. Materiali Costruttivi")

    p = doc.add_paragraph(
        "La veste cromatica ed ergetica di Castel del Monte deriva dall'impiego sapiente di tre materiali principali, "
        "la cui combinazione crea un effetto visivo di grande raffinatezza:"
    )

    mat_list = [
        ("Pietra Calcarea Locale:", "Costituisce l'ossatura e il rivestimento primario delle murature esterne e interne. Presenta tonalità che variano dal bianco-avorio al rosa sfumato a seconda della luce solare."),
        ("Breccia Sveva (Marmo Brecciato):", "Un calcare brecciato roseo-violaceo e rossastro utilizzato per gli elementi decorativi e strutturali di maggior pregio, quali gli stipiti dei portali d'ingresso, i camini, le modanature delle finestre e le semicolonne delle sale."),
        ("Marmo Bianco Carrara / Parian:", "Utilizzato originariamente per le ricche lastre di rivestimento parietale, le pavimentazioni a mosaico e i bassorilievi decorativi. Purtroppo, la quasi totalità dei marmi è andata perduta nei secoli a causa di spoliazioni sistematiche."),
        ("Paste Vitree e Mosaici:", "Tracce residue testimoniano la presenza di decorazioni musive e inserti in terracotta dorata e pasta vitrea che impreziosivano le sale del piano superiore.")
    ]

    for m_title, m_desc in mat_list:
        mp = doc.add_paragraph(style='List Bullet')
        mp.paragraph_format.space_after = Pt(4)
        mp.paragraph_format.line_spacing = 1.15
        rm_t = mp.add_run(m_title + " ")
        rm_t.font.bold = True
        rm_t.font.color.rgb = COLOR_NAVY
        rm_d = mp.add_run(m_desc)

    # --- 4. EVOLUZIONE STORICA E STATO DI CONSERVAZIONE ---
    add_section_header("4. Evoluzione Storica e Restauro")

    p = doc.add_paragraph(
        "La storia di Castel del Monte è caratterizzata da diverse fasi d'uso e trasformazione che ne hanno segnato l'aspetto:"
    )

    evo_list = [
        ("Periodo Svevo (XIII Secolo):", "Sotto Federico II il castello visse il suo periodo di massimo splendore, impiegato per attività di rappresentanza, riunioni di corte e battute di caccia col falcone."),
        ("Periodo Angioino (Tardo XIII - XIV Secolo):", "Con la caduta degli Svevi e l'avvento di Carlo I d'Angiò, la struttura fu trasformata in prigione di stato. Vi furono reclusi per oltre trent'anni i tre figli di Manfredi di Svevia (Enrico, Federico e Azzolino) e nobili avversari."),
        ("Epoca Nobiliare e Abbandono (XV - XIX Secolo):", "Il castello passò a diverse famiglie feudali (Del Balzo, Carafa d'Andria). Durante la peste del 1656 servì da rifugio per le famiglie nobili, ma negli anni successivi subì un progressivo abbandono. Nel XVIII secolo venne sistematicamente depredato di marmi, arredi e rilievi scolpiti."),
        ("Acquisizione Statale e Restauri (1876 - Oggi):", "Nel 1876 lo Stato Italiano acquistò il monumento per la somma di 25.000 lire da Lord Carafa, trovandolo in condizioni precarie. A partire dal 1879 vennero avviati radicali interventi di consolidamento e restauro curati dagli architetti Giuseppe Della Monica e successivamente Felice Ragno. Nel XX secolo ulteriori interventi conservativi hanno ripristinato la tenuta statica ed idraulica delle coperture, restituendo la struttura al pubblico godimento.")
    ]

    for e_title, e_desc in evo_list:
        ep = doc.add_paragraph(style='List Bullet')
        ep.paragraph_format.space_after = Pt(4)
        ep.paragraph_format.line_spacing = 1.15
        re_t = ep.add_run(e_title + " ")
        re_t.font.bold = True
        re_t.font.color.rgb = COLOR_NAVY
        re_d = ep.add_run(e_desc)

    # Footer note
    footer_p = doc.add_paragraph()
    footer_p.paragraph_format.space_before = Pt(20)
    footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    frun = footer_p.add_run("Documento tecnico compilato ad uso informativo e conservativo | Fonte: Ministero della Cultura & UNESCO World Heritage")
    frun.font.name = 'Calibri'
    frun.font.size = Pt(8.5)
    frun.font.italic = True
    frun.font.color.rgb = RGBColor(0x71, 0x80, 0x96)

    output_path = "Scheda_Tecnica_Castel_del_Monte.docx"
    doc.save(output_path)
    print(f"Document created successfully: {output_path}")

create_document()