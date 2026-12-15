from pathlib import Path
import json, math, os
from docx import Document
from docx.shared import Inches, Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT=Path(__file__).resolve().parents[1]
G=ROOT/'hasil'/'grafik'
T=ROOT/'hasil'/'tabel'
DATA=json.loads((ROOT/'hasil'/'ringkasan_hasil.json').read_text(encoding='utf-8'))
RES=DATA['baseline_results']

# ---------- DOCX formatting helpers ----------
def set_cell_shading(cell, fill):
    tcPr=cell._tc.get_or_add_tcPr()
    shd=tcPr.find(qn('w:shd'))
    if shd is None:
        shd=OxmlElement('w:shd'); tcPr.append(shd)
    shd.set(qn('w:fill'), fill)

def set_cell_border(cell, **kwargs):
    tc=cell._tc; tcPr=tc.get_or_add_tcPr()
    tcBorders=tcPr.first_child_found_in('w:tcBorders')
    if tcBorders is None:
        tcBorders=OxmlElement('w:tcBorders'); tcPr.append(tcBorders)
    for edge in ('top','left','bottom','right','insideH','insideV'):
        if edge in kwargs:
            tag='w:{}'.format(edge); element=tcBorders.find(qn(tag))
            if element is None:
                element=OxmlElement(tag); tcBorders.append(element)
            for key,val in kwargs[edge].items(): element.set(qn('w:'+key), str(val))

def set_repeat_table_header(row):
    trPr=row._tr.get_or_add_trPr()
    tblHeader=OxmlElement('w:tblHeader'); tblHeader.set(qn('w:val'),'true'); trPr.append(tblHeader)

def set_run_font(run, size=11, bold=False, italic=False, color=None, name='Times New Roman'):
    run.font.name=name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), name)
    run.font.size=Pt(size); run.bold=bold; run.italic=italic
    if color: run.font.color.rgb=RGBColor(*color)

def add_page_field(paragraph):
    r=paragraph.add_run()
    fldChar1=OxmlElement('w:fldChar'); fldChar1.set(qn('w:fldCharType'),'begin')
    instrText=OxmlElement('w:instrText'); instrText.set(qn('xml:space'),'preserve'); instrText.text=' PAGE '
    fldChar2=OxmlElement('w:fldChar'); fldChar2.set(qn('w:fldCharType'),'end')
    r._r.append(fldChar1); r._r.append(instrText); r._r.append(fldChar2)
    set_run_font(r,9)

def setup_doc(doc, short_title='FISIKA TERAPAN', footer_label='Laporan studi kasus - Desember 2026'):
    sec=doc.sections[0]
    sec.page_width=Cm(21); sec.page_height=Cm(29.7)
    sec.top_margin=Cm(2.3); sec.bottom_margin=Cm(2.1); sec.left_margin=Cm(2.7); sec.right_margin=Cm(2.3)
    sec.header_distance=Cm(1.1); sec.footer_distance=Cm(1.0)
    styles=doc.styles
    normal=styles['Normal']; normal.font.name='Times New Roman'; normal._element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman'); normal.font.size=Pt(11)
    normal.paragraph_format.space_after=Pt(6); normal.paragraph_format.line_spacing=1.15
    for sty,size,color in [('Title',22,(31,55,84)),('Heading 1',16,(31,55,84)),('Heading 2',13,(46,83,122)),('Heading 3',11,(46,83,122))]:
        s=styles[sty]; s.font.name='Times New Roman'; s._element.rPr.rFonts.set(qn('w:eastAsia'),'Times New Roman'); s.font.size=Pt(size); s.font.bold=True; s.font.color.rgb=RGBColor(*color)
        s.paragraph_format.space_before=Pt(12 if sty!='Title' else 0); s.paragraph_format.space_after=Pt(6); s.paragraph_format.keep_with_next=True
    header=sec.header.paragraphs[0]; header.alignment=WD_ALIGN_PARAGRAPH.RIGHT
    rr=header.add_run(short_title+'  |  TEKNIK INSTRUMENTASI'); set_run_font(rr,8,bold=True,color=(90,100,110))
    footer=sec.footer.paragraphs[0]; footer.alignment=WD_ALIGN_PARAGRAPH.CENTER
    rr=footer.add_run(footer_label+'  |  '); set_run_font(rr,8,color=(90,100,110)); add_page_field(footer)
    doc.core_properties.author=''
    doc.core_properties.last_modified_by=''

def add_p(doc, text='', boldlead=None, align=None, italic=False, size=11, color=None, space_after=6):
    p=doc.add_paragraph()
    if align is not None: p.alignment=align
    p.paragraph_format.space_after=Pt(space_after)
    if boldlead and text.startswith(boldlead):
        r=p.add_run(boldlead); set_run_font(r,size,bold=True,color=color)
        r=p.add_run(text[len(boldlead):]); set_run_font(r,size,italic=italic,color=color)
    else:
        r=p.add_run(text); set_run_font(r,size,italic=italic,color=color)
    return p

def add_bullet(doc, text, level=0):
    p=doc.add_paragraph(style='List Bullet' if level==0 else 'List Bullet 2')
    p.paragraph_format.space_after=Pt(3)
    r=p.add_run(text); set_run_font(r,10.5)
    return p

def add_num(doc, text):
    p=doc.add_paragraph(style='List Number'); p.paragraph_format.space_after=Pt(3)
    r=p.add_run(text); set_run_font(r,10.5); return p

def add_eq(doc, text):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before=Pt(2); p.paragraph_format.space_after=Pt(6)
    r=p.add_run(text); set_run_font(r,11,bold=True,name='Times New Roman',color=(30,45,60))
    return p

def add_table(doc, headers, rows, widths=None, font=8.8):
    table=doc.add_table(rows=1, cols=len(headers)); table.alignment=WD_TABLE_ALIGNMENT.CENTER; table.style='Table Grid'
    hdr=table.rows[0]; set_repeat_table_header(hdr)
    for i,h in enumerate(headers):
        cell=hdr.cells[i]; set_cell_shading(cell,'1F456E'); cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p=cell.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r=p.add_run(str(h)); set_run_font(r,font,bold=True,color=(255,255,255))
    for ridx,row in enumerate(rows):
        cells=table.add_row().cells
        for i,val in enumerate(row):
            cells[i].vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if ridx%2==1: set_cell_shading(cells[i],'EDF2F7')
            p=cells[i].paragraphs[0]; p.paragraph_format.space_after=Pt(1); p.paragraph_format.space_before=Pt(1)
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER if i>0 else WD_ALIGN_PARAGRAPH.LEFT
            r=p.add_run(str(val)); set_run_font(r,font)
    if widths:
        for row in table.rows:
            for i,w in enumerate(widths):
                row.cells[i].width=Inches(w)
    doc.add_paragraph().paragraph_format.space_after=Pt(1)
    return table

def add_fig(doc, filename, caption, width=6.0):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after=Pt(2)
    p.add_run().add_picture(str(G/filename), width=Inches(width))
    cap=doc.add_paragraph(); cap.alignment=WD_ALIGN_PARAGRAPH.CENTER; cap.paragraph_format.space_after=Pt(7)
    r=cap.add_run(caption); set_run_font(r,9,italic=True,color=(85,85,85))

def add_chapter(doc, title, intro=None):
    doc.add_heading(title, level=1)
    if intro: add_p(doc,intro)

def cover(doc, title, subtitle, top_label='LAPORAN STUDI KASUS'):
    for _ in range(3): doc.add_paragraph()
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run(top_label); set_run_font(r,14,bold=True,color=(46,83,122))
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(10)
    r=p.add_run(title); set_run_font(r,24,bold=True,color=(31,55,84))
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run(subtitle); set_run_font(r,13,bold=True,color=(80,90,100))
    for _ in range(3): doc.add_paragraph()
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run('Disusun untuk memenuhi tugas Mata Kuliah Fisika Terapan'); set_run_font(r,11)
    for _ in range(3): doc.add_paragraph()
    details=[('Nama','Rafli Hilmi Effendy'),('NRP','2042251103'),('Program Studi','Teknik Instrumentasi'),('Institusi','Departemen Teknik Instrumentasi, Fakultas Vokasi ITS'),('Tahun','2026')]
    tbl=doc.add_table(rows=0, cols=2); tbl.alignment=WD_TABLE_ALIGNMENT.CENTER
    for k,v in details:
        cells=tbl.add_row().cells; cells[0].width=Inches(1.45); cells[1].width=Inches(4.1)
        for c in cells: set_cell_border(c,top={'val':'nil'},bottom={'val':'nil'},left={'val':'nil'},right={'val':'nil'})
        r=cells[0].paragraphs[0].add_run(k); set_run_font(r,10.5,bold=True)
        r=cells[1].paragraphs[0].add_run(': '+v); set_run_font(r,10.5)
    doc.add_page_break()

def add_contents(doc, items):
    doc.add_heading('DAFTAR ISI', level=1)
    for item in items:
        p=doc.add_paragraph(); p.paragraph_format.left_indent=Cm(0.3); p.paragraph_format.space_after=Pt(3)
        r=p.add_run(item); set_run_font(r,10.5)
    doc.add_page_break()

# ---------- Main integrated report ----------
doc=Document(); setup_doc(doc,'LAPORAN FISIKA TERAPAN')
cover(doc,'FISIKA TERAPAN','DINAMIKA ROTASI DAN MEKANIKA FLUIDA')
add_chapter(doc,'RINGKASAN')
add_p(doc,'Laporan ini menyajikan empat studi kasus terapan yang relevan dengan Teknik Instrumentasi: (1) Spiderwheel menggelinding pada bidang miring dengan parameter yang diadaptasi dari Mears (2015), (2) piringan berputar akibat massa gantung dengan gesekan poros Coulomb dan viskos, (3) pengurasan tangki silinder melalui orifis, dan (4) viskometer bola jatuh untuk estimasi viskositas gliserol. Setiap kasus diturunkan dari hukum dasar, dihitung dengan satuan SI, diuji melalui program Python, dan dikaitkan dengan sensor serta sumber ketidakpastian.')
add_p(doc,'Hasil utama model menunjukkan bahwa pada Spiderwheel dengan massa geser pada r = 0,196 m, momen inersia model sebesar 0,2091 kg m² dan kecepatan akhir sekitar 0,358 m/s. Pada sistem piringan, pengabaian rugi poros menghasilkan estimasi inersia sekitar 12,27% lebih tinggi pada kondisi dasar. Tangki silinder berdiameter 1,0 m dengan outlet 50 mm dan head awal 2,0 m diperkirakan kosong dalam 6,87 menit. Pada viskometer bola jatuh, penggunaan koreksi dinding Faxén menurunkan estimasi viskositas dari 1,627 Pa s menjadi nilai acuan 1,490 Pa s pada model.')
add_p(doc,'Seluruh keluaran merupakan hasil simulasi numerik berdasarkan parameter yang dinyatakan, bukan data pengukuran lapangan. Validasi eksperimen masih diperlukan sebelum hasil digunakan untuk desain atau keputusan operasi.')
add_p(doc,'Kata kunci: dinamika rotasi, momen inersia, Spiderwheel, tangki dikuras, hukum Torricelli, viskositas, Stokes, viskometer bola jatuh.',italic=True,size=10)

add_contents(doc,[
'BAB I  Pendahuluan','BAB II  Landasan Teori','BAB III  Metode, parameter, dan perangkat komputasi',
'BAB IV  Dinamika Rotasi - Kasus 1: Spiderwheel (Mears)','BAB V  Dinamika Rotasi - Kasus 2: Piringan dan massa gantung',
'BAB VI  Mekanika Fluida - Kasus 1: Tangki dikuras','BAB VII  Mekanika Fluida - Kasus 2: Viskometer bola jatuh',
'BAB VIII  Kaitan instrumentasi dan verifikasi','BAB IX  Kesimpulan dan saran','Daftar Pustaka'])

# Chapter I
add_chapter(doc,'BAB I. PENDAHULUAN')
doc.add_heading('1.1 Latar Belakang',level=2)
add_p(doc,'Fisika terapan menghubungkan hukum dasar mekanika dengan perilaku peralatan teknik. Dalam instrumentasi, pengukuran kecepatan sudut, posisi, debit, tekanan, level, waktu jatuh, serta temperatur diperlukan untuk menilai keadaan proses dan memeriksa apakah sebuah model fisika sesuai dengan sistem nyata. Dinamika rotasi menjelaskan respons komponen berputar, sedangkan mekanika fluida menjelaskan aliran, pengosongan wadah, dan pengukuran viskositas.')
doc.add_heading('1.2 Rumusan Masalah',level=2)
for x in [
'Bagaimana redistribusi delapan massa geser pada Spiderwheel mengubah momen inersia, percepatan, waktu tempuh, dan kecepatan akhir saat menggelinding?',
'Bagaimana massa gantung dan rugi gesek poros memengaruhi percepatan piringan serta bias estimasi momen inersia?',
'Bagaimana tinggi muka air, diameter tangki, dan diameter outlet menentukan debit sesaat serta waktu pengosongan tangki?',
'Bagaimana kecepatan terminal bola dalam gliserol dapat digunakan untuk mengestimasi viskositas setelah memperhitungkan efek dinding tabung?',
'Bagaimana hasil program numerik diverifikasi terhadap solusi analitik atau keseimbangan fisika, dan apa batas validasinya?']:
    add_num(doc,x)
doc.add_heading('1.3 Tujuan',level=2)
for x in ['Menerapkan persamaan dinamika rotasi dan mekanika fluida pada empat studi kasus yang spesifik.','Menuliskan asumsi, parameter, persamaan, penurunan, dan satuan secara konsisten.','Menyediakan kode Python yang dapat dijalankan ulang dengan parameter yang mudah diubah.','Membandingkan hasil numerik dengan solusi analitik dan pemeriksaan konsistensi.','Menjelaskan pemilihan sensor, rantai pengukuran, potensi bias, dan keterbatasan model.']:
    add_bullet(doc,x)
doc.add_heading('1.4 Ruang Lingkup dan Metode',level=2)
add_p(doc,'Metode yang digunakan adalah studi kasus berbasis model. Dua studi rotasi dipertahankan, dengan kasus pertama diubah dari model benda uji generik menjadi Spiderwheel berparameter Mears (2015). Dua studi fluida membahas pengurasan tangki dan viskometer bola jatuh. Parameter yang tidak tersedia secara eksplisit dalam sumber dinyatakan sebagai asumsi atau interpretasi geometri. Persamaan analitik digunakan sebagai pembanding untuk perhitungan numerik; simulasi tidak dianggap sebagai bukti validasi terhadap alat fisik.')

# Chapter II
add_chapter(doc,'BAB II. LANDASAN TEORI')
doc.add_heading('2.1 Besaran dan hukum dasar dinamika rotasi',level=2)
add_p(doc,'Torsi merupakan momen gaya terhadap sumbu putar. Untuk gaya tangensial, τ = F r. Hukum II Newton untuk rotasi menyatakan jumlah torsi sama dengan hasil kali momen inersia dan percepatan sudut. Momen inersia bergantung pada massa dan jaraknya dari sumbu, sehingga massa yang berpindah lebih jauh dari sumbu menaikkan I.')
add_eq(doc,'Στ = I α       ;       I = ∫ r² dm       ;       E_rot = ½ I ω²')
add_p(doc,'Untuk cakram pejal homogen, I = ½ M R². Jika torsi netto konstan, α konstan dan ω(t) = ω₀ + αt. Hubungan kinematika sudut sepadan dengan gerak lurus, dengan ω sebagai kecepatan sudut dan α sebagai percepatan sudut.')
doc.add_heading('2.2 Menggelinding tanpa selip',level=2)
add_p(doc,'Pada benda menggelinding tanpa selip, kecepatan titik kontak relatif terhadap bidang sesaat sama dengan nol. Hubungan kinematik antara translasi pusat massa dan rotasi terhadap poros adalah v = ωR serta a = αR. Energi potensial gravitasi berubah menjadi energi kinetik translasi dan rotasi. Gaya gesek statis menyediakan torsi tetapi tidak selalu melakukan kerja pada titik kontak ideal.')
add_eq(doc,'M g Δh = ½ M v² + ½ I ω²,       ω = v/R')
doc.add_heading('2.3 Aliran keluar dari tangki',level=2)
add_p(doc,'Hukum kontinuitas menyatakan laju perubahan volume fluida dalam tangki sama dengan debit yang keluar dengan tanda negatif. Untuk tangki berpenampang tetap, A_t dh/dt = -Q. Persamaan Bernoulli antara permukaan bebas dan orifis, dengan tekanan atmosfer sama, kecepatan permukaan kecil, serta rugi ideal diabaikan, memberi kecepatan Torricelli v = √(2gh). Debit nyata didekati dengan koefisien debit C_d.')
add_eq(doc,'Q = C_d A_o √(2gh),       A_t dh/dt = -Q')
add_p(doc,'Untuk tangki silinder dengan area A_t dan orifis tetap, persamaan dapat diintegrasikan. Hasilnya menunjukkan tinggi muka air berkurang mengikuti kuadrat dari fungsi linear terhadap waktu, sementara debit sesaat sebanding dengan akar tinggi muka air.')
add_eq(doc,'h(t) = [√h₀ - (C_d A_o/A_t) √(g/2) t]²')
add_eq(doc,'t_kosong = (A_t/A_o) √(2h₀/g) / C_d')
doc.add_heading('2.4 Viskositas dan hukum Stokes',level=2)
add_p(doc,'Viskositas dinamis μ mengukur tahanan internal fluida terhadap deformasi geser dan memiliki satuan Pa s. Untuk bola kecil yang bergerak perlahan di dalam fluida Newtonian, gaya hambat Stokes adalah F_D = 3π μ d v. Ketika bola mencapai kecepatan terminal, resultan gaya sama dengan nol: berat dikurangi gaya apung sama dengan gaya hambat. Hubungan tersebut memberikan persamaan estimasi viskositas.')
add_eq(doc,'μ = d² (ρ_s - ρ_f) g / (18 v_t)')
add_p(doc,'Persamaan Stokes memerlukan aliran dengan bilangan Reynolds partikel sangat kecil, bola sudah mencapai kecepatan terminal, fluida Newtonian, serta gangguan dinding dan ujung tabung cukup kecil atau dikoreksi. Dalam tabung silinder, dinding memperlambat bola. Faktor dinding Faxén yang digunakan di sini adalah pendekatan deret untuk rasio λ = d/D yang kecil:')
add_eq(doc,'F_w = 1 - 2,10444 λ + 2,08877 λ³ - 0,94813 λ⁵')
add_eq(doc,'v_∞ = v_ukur / F_w,       μ = F_w d² (ρ_s - ρ_f) g / (18 v_ukur)')
add_p(doc,'Bilangan Reynolds partikel dihitung dengan Re = ρ_f v d/μ. Nilai Re yang kecil mendukung penggunaan pendekatan Stokes; koreksi inersia Oseen dapat diperlukan bila Re tidak lagi sangat kecil. Sumber NIST merekomendasikan rasio d/D kecil (sekitar 0,05 atau lebih kecil), posisi jatuh di sumbu tabung, pengukuran diameter bola yang konsisten, serta pengulangan waktu jatuh [6].')

# Chapter III
add_chapter(doc,'BAB III. METODE, PARAMETER, DAN PERANGKAT KOMPUTASI')
doc.add_heading('3.1 Pemetaan terhadap cakupan rubrik',level=2)
add_p(doc,'Laporan ini disusun mengikuti bukti utama pada rubrik yang diberikan: rumusan kasus dan sumber; model, diagram, penurunan, serta satuan; program dan keterulangan; verifikasi dan batas validasi; eksperimen numerik dan grafik; kaitan instrumentasi; serta kelengkapan komunikasi. Kriteria penguasaan individu tetap perlu dibuktikan oleh mahasiswa melalui penjelasan lisan, perubahan parameter, dan kontribusi yang benar-benar dilakukan.')
doc.add_heading('3.2 Lingkungan komputasi',level=2)
add_p(doc,'Program utama tersimpan pada python/simulasi_fisika_terapan.py. Program memakai Python 3, NumPy, dan Matplotlib. Program menghasilkan ringkasan hasil dalam JSON, tabel variasi dalam CSV, dan grafik PNG. Parameter dasar terkumpul pada bagian PARAMETER di awal file sehingga dapat diubah tanpa menelusuri seluruh kode.')
doc.add_heading('3.3 Kategori parameter',level=2)
add_table(doc,['Kategori','Cara penetapan','Contoh'],[
('Sumber terbit','Diambil dari publikasi atau referensi sifat fluida','Mears: M = 7,47 kg; m_g = 0,67349 kg; r = 0,076-0,306 m. Gliserol: ρ = 1260 kg/m³; μ = 1,490 Pa s pada 20 °C.'),
('Asumsi rancangan','Dipilih untuk membangun studi kasus terukur','Koefisien gesek statis Spiderwheel 0,40; C_d tangki 0,62; bola baja ρ_s = 7850 kg/m³.'),
('Asumsi geometri','Dipilih untuk melengkapi parameter yang tidak dinyatakan sumber','Radius efektif poros Spiderwheel R = 0,0250 m; bukan angka eksplisit Mears dan wajib dikonfirmasi dengan pengukuran langsung.'),
('Hasil simulasi','Dihitung oleh persamaan dan kode','Percepatan, waktu jatuh, debit, waktu pengosongan, dan estimasi viskositas.')],font=8.4)
add_p(doc,'Pembedaan kategori ini penting: angka simulasi bukan hasil eksperimen. Radius efektif poros R = 0,0250 m adalah asumsi rancangan yang diperlukan model, bukan data yang dinyatakan eksplisit dalam artikel Mears; karena itu hasil kuantitatif percepatan dan waktu harus dihitung ulang jika radius alat sebenarnya berbeda.')

# Chapter IV Mears
add_chapter(doc,'BAB IV. DINAMIKA ROTASI - KASUS 1: SPIDERWHEEL (MEARS)')
doc.add_heading('4.1 Rumusan kasus',level=2)
add_p(doc,'Sebuah Spiderwheel dilepas dari keadaan diam pada bidang miring. Delapan massa aluminium dapat digeser secara simetris sepanjang spoke tanpa menambah atau mengurangi massa total. Pertanyaan yang dianalisis: bagaimana posisi massa geser mengubah momen inersia model dan memengaruhi percepatan, kecepatan akhir, waktu tempuh, serta syarat menggelinding tanpa selip? Mears melaporkan bahwa pemindahan massa menjauhi sumbu menaikkan momen inersia dan memperlambat gerak translasi [1].')
add_fig(doc,'diagram_spiderwheel.png','Gambar 4.1. Skema konseptual Spiderwheel pada lintasan miring; delapan massa dipasang simetris pada dua hub.',5.7)
doc.add_heading('4.2 Data dan asumsi',level=2)
add_table(doc,['Parameter','Nilai dasar','Asal / catatan'],[
('Massa total Spiderwheel, M','7,47 kg','Mears [1]'),('Massa satu massa geser, m_g','0,67349 ± 0,00059 kg','Mears [1]'),('Jumlah massa geser','8','Mears [1]'),('Massa hub, m_h','2,081 kg','Mears [1]'),('Radius hub, r_h','0,0455 m','Mears [1]'),('Posisi massa geser, r','0,196 m (baseline)','Mears [1], rentang 0,076-0,306 m'),('Lintasan, L','1,050 m','Mears [1]'),('Penurunan tinggi, Δh','0,300 m','Kondisi demonstrasi Mears [1]'),('Radius efektif poros, R','0,0250 m','Asumsi rancangan; tidak dinyatakan eksplisit oleh Mears, perlu verifikasi alat'),('Koefisien gesek statis, μ_s','0,40','Asumsi simulasi untuk pemeriksaan selip'),('Gravitasi, g','9,80665 m/s²','Nilai standar yang digunakan di program')],font=8.2)
add_p(doc,'Asumsi: massa geser identik dan berpasangan simetris; bagian Spiderwheel selain massa geser didekati sebagai hub silinder pejal; kontribusi momen inersia spoke diabaikan sebagaimana penyederhanaan yang dibahas Mears; benda menggelinding tanpa selip; hambatan udara dan rugi guling diabaikan; lintasan kaku dan lurus. Artikel menyatakan model massa titik + hub silinder cocok dengan data setelah titik radius minimum dikeluarkan dari fitting karena massa bersentuhan dengan hub [1]. Oleh sebab itu, titik r = 0,076 m tetap ditampilkan sebagai batas model, bukan diperlakukan sebagai fitting ideal yang setara dengan titik lainnya.')
doc.add_heading('4.3 Model dan penurunan',level=2)
add_p(doc,'Momen inersia model terhadap sumbu poros terdiri dari delapan massa geser dan hub silinder:')
add_eq(doc,'I(r) = 8 m_g r² + ½ m_h r_h²')
add_p(doc,'Persamaan gaya translasi sepanjang bidang dan torsi terhadap poros adalah:')
add_eq(doc,'M g sinθ - f = M a       ;       f R = I α       ;       a = α R')
add_p(doc,'Dari hubungan tanpa selip, α = a/R sehingga f = I a/R². Substitusi ke persamaan translasi menghasilkan:')
add_eq(doc,'a = g sinθ / [1 + I/(M R²)]')
add_eq(doc,'v = √(2aL)       ;       t = √(2L/a)       ;       α = a/R')
add_p(doc,'Gaya gesek statis minimum dihitung dari f/N, dengan N = M g cosθ:')
add_eq(doc,'μ_s,min = [I/(M R² + I)] tanθ')
add_p(doc,'Sudut lintasan dari geometri demonstrasi adalah θ = sin⁻¹(Δh/L) = sin⁻¹(0,300/1,050) = 16,60°. Model tanpa selip hanya berlaku jika μ_s aktual tidak lebih kecil dari μ_s,min.')
doc.add_heading('4.4 Perhitungan kondisi dasar',level=2)
add_p(doc,'Untuk r = 0,196 m:')
add_eq(doc,'I = 8(0,67349)(0,196²) + ½(2,081)(0,0455²) = 0,20914 kg m²')
add_eq(doc,'a = 9,80665 sin(16,60°) / [1 + 0,20914/(7,47 × 0,0250²)] = 0,06118 m/s²')
add_eq(doc,'α = 2,447 rad/s² ;  v = 0,35845 m/s ;  t = 5,859 s')
add_eq(doc,'μ_s,min = 0,2916 < μ_s,asumsi = 0,40')
add_p(doc,'Kondisi dasar memenuhi syarat tanpa selip di dalam model. Energi potensial M g Δh dibandingkan dengan jumlah energi kinetik translasi dan rotasi memberi residu numerik sekitar -3,6 × 10⁻¹⁵ J, yaitu nol dalam batas pembulatan floating-point.')
doc.add_heading('4.5 Eksperimen numerik',level=2)
rows=[]
for x in DATA['baseline_results']['rotation_case_1_spiderwheel'] if False else []: pass
k1rows=DATA['rotation_case_2_bias_sweep'] # independent placeholder only
# read K1 CSV
import csv
with open(T/'rotasi_kasus1_spiderwheel.csv',newline='',encoding='utf-8-sig') as f: rr=list(csv.DictReader(f))
for x in rr:
    rows.append([f"{float(x['r_slider_m']):.3f}",f"{float(x['I_model_kgm2']):.4f}",f"{float(x['v_end_m_s']):.3f}",f"{float(x['t_run_s']):.2f}",f"{float(x['mu_s_min']):.3f}"])
add_table(doc,['r (m)','I (kg m²)','v akhir (m/s)','t (s)','μ_s,min'],rows,font=8.6)
add_fig(doc,'rotasi_k1_I_vs_r.png','Gambar 4.2. Momen inersia model meningkat sebanding dengan kuadrat posisi massa geser.',5.8)
add_fig(doc,'rotasi_k1_kecepatan_vs_r.png','Gambar 4.3. Kecepatan akhir menurun saat massa geser dipindah menjauhi poros.',5.8)
add_fig(doc,'rotasi_k1_batas_selip.png','Gambar 4.4. Kebutuhan koefisien gesek statis minimum dibandingkan dengan asumsi μ_s = 0,40.',5.8)
add_p(doc,'Secara kuantitatif, pada rentang posisi massa 0,076-0,306 m, I model naik dari sekitar 0,0333 menjadi 0,5067 kg m². Kecepatan akhir turun dari sekitar 0,851 menjadi 0,232 m/s dan waktu tempuh meningkat dari 2,47 menjadi 9,06 s. Hal ini menunjukkan bahwa distribusi massa, bukan hanya massa total, menentukan respons rotasi. Titik radius minimum memerlukan kehati-hatian karena artikel melaporkan massa dapat menyentuh hub.')
doc.add_heading('4.6 Kaitan instrumentasi dan keterbatasan',level=2)
add_p(doc,'Waktu tempuh dapat diukur dengan dua photogate atau sensor optik pada titik awal dan akhir lintasan 1,050 m. Tinggi dan panjang lintasan diukur dengan mistar/pita ukur, sedangkan sudut dapat diperiksa menggunakan inclinometer digital. Data waktu, jarak, dan sudut digunakan untuk menghitung a = 2L/t², v = 2L/t, lalu mengestimasi I atau memeriksa prediksi model. Bias utama berasal dari pelepasan yang tidak serempak, benda berputar tidak simetris, selip, deformasi karet poros, dan pembacaan dimensi. Radius poros 0,0250 m merupakan asumsi rancangan, bukan angka eksplisit Mears; ukur radius efektif selubung karet pada alat sebenarnya lalu hitung ulang model sebelum membandingkan dengan eksperimen.')

# Chapter V K2
add_chapter(doc,'BAB V. DINAMIKA ROTASI - KASUS 2: PIRINGAN DAN MASSA GANTUNG')
doc.add_heading('5.1 Rumusan kasus dan parameter',level=2)
add_p(doc,'Sebuah piringan pejal pada poros diputar oleh massa gantung melalui tali yang melilit drum kecil. Sudut putar direkam menggunakan encoder inkremental. Kasus ini mempertahankan model dua komponen utama: piringan berinersia dan massa gantung, dengan gesekan poros berupa torsi Coulomb serta komponen viskos yang sebanding dengan kecepatan sudut.')
add_fig(doc,'diagram_piringan_katrol.png','Gambar 5.1. Skema sistem piringan, drum, tali, dan massa gantung.',5.4)
add_table(doc,['Parameter','Nilai dasar'],[
('Massa piringan, M_d','1,00 kg'),('Radius piringan, R_d','0,100 m'),('Massa gantung, m','0,100 kg'),('Radius drum, r','0,020 m'),('Tinggi jatuh, h','0,800 m'),('Torsi gesek Coulomb, τ_f','0,0010 N m'),('Koefisien gesek viskos, b','0,0002 N m s'),('Encoder','600 PPR, decoding x4 = 2400 hitungan/putaran'),('Gravitasi, g','9,80665 m/s²')],font=8.7)
add_p(doc,'Asumsi: piringan pejal homogen; tali ringan, tak mulur dan tidak selip pada drum; jari-jari drum konstan; massa gantung bergerak vertikal; gesekan poros diringkas menjadi τ_f + bω; hambatan udara diabaikan.')
doc.add_heading('5.2 Model dan penyelesaian',level=2)
add_eq(doc,'I = ½ M_d R_d²       ;       a = α r       ;       J = I + m r²')
add_eq(doc,'m g - T = m a       ;       T r - τ_f - bω = I α')
add_p(doc,'Dengan mengeliminasi tegangan T dan menggunakan a = αr serta α = dω/dt diperoleh persamaan gerak:')
add_eq(doc,'J dω/dt = m g r - τ_f - bω')
add_p(doc,'Untuk b > 0 dan ω(0) = 0, solusi kecepatan sudut:')
add_eq(doc,'ω(t) = [(m g r - τ_f)/b] [1 - exp(-bt/J)]')
add_p(doc,'Perpindahan massa gantung didapat dari y(t) = r ∫ω dt. Waktu jatuh sampai h dicari dari akar numerik y(t) = h. Untuk pemeriksaan bias, percepatan rata-rata 2h/t² dipakai sebagai estimasi sederhana; nilai inersia yang diperoleh dengan mengabaikan rugi poros dibandingkan dengan I sebenarnya.')
add_eq(doc,'I_est,naif = m g r / α_rata-rata - m r²       ;       bias = 100 (I_est - I)/I')
doc.add_heading('5.3 Hasil kondisi dasar',level=2)
k2=RES['rotation_case_2_disk_hanging_mass']
add_table(doc,['Besaran','Hasil'],[
('Momen inersia piringan I','0,005000 kg m²'),('J = I + mr²','0,005040 kg m²'),('Percepatan sudut awal α₀','3,693 rad/s²'),('Waktu massa turun 0,80 m','4,802 s'),('Kecepatan sudut akhir','16,147 rad/s'),('Kecepatan massa akhir','0,3229 m/s'),('Tegangan tali di akhir','0,9746 N'),('I estimasi jika gesekan diabaikan','0,005613 kg m²'),('Bias estimasi I','+12,27%')],font=8.6)
add_p(doc,'Ketika torsi gesek dan gesekan viskos diabaikan dalam estimasi, energi rugi poros terbaca seolah-olah sebagai momen inersia tambahan. Pada kasus dasar, energi potensial berkurang sebesar 0,784532 J; energi kinetik akhir 0,657039 J; kerja gesek Coulomb 0,040000 J; disipasi viskos 0,087493 J. Residu neraca energi sekitar -9,5 × 10⁻¹¹ J.')
doc.add_heading('5.4 Variasi massa dan analisis',level=2)
add_table(doc,['Massa piringan (kg) / massa gantung (kg)','0,05','0,10','0,20','0,40'],[
('0,5',[f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==0.5][0],
      [f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==0.5][1],
      [f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==0.5][2],
      [f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==0.5][3]),
('1,0',[f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==1.0][0],
      [f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==1.0][1],
      [f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==1.0][2],
      [f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==1.0][3]),
('2,0',[f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==2.0][0],
      [f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==2.0][1],
      [f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==2.0][2],
      [f"{x['bias_naive_percent']:.1f}%" for x in DATA['rotation_case_2_bias_sweep'] if x['M_disk_kg']==2.0][3])],font=8.5)
add_fig(doc,'rotasi_k2_bias.png','Gambar 5.2. Bias meningkat pada massa gantung yang kecil dan menurun ketika massa penggerak diperbesar.',5.8)
add_p(doc,'Pada seluruh kombinasi, bias positif karena torsi poros yang diabaikan menambah kebutuhan torsi penggerak. Untuk massa piringan 1 kg, bias turun dari 22,14% pada massa gantung 0,05 kg menjadi 4,52% pada 0,40 kg. Penggunaan massa gantung yang lebih besar memperbesar torsi penggerak relatif terhadap rugi gesek, tetapi batas mekanis dan keselamatan tetap harus diperhatikan.')
doc.add_heading('5.5 Instrumentasi dan batas model',level=2)
add_p(doc,'Encoder inkremental 600 PPR dengan decoding x4 memberi 2400 hitungan per putaran, setara 0,15° per hitungan. Pulsa A/B dibaca oleh pencacah/timer mikrokontroler, lalu sudut θ(t), kecepatan sudut ω(t), dan percepatan sudut α(t) dihitung. Load cell dapat digunakan untuk memeriksa gaya pada massa gantung, sedangkan torque transducer atau uji perlambatan bebas dapat digunakan untuk mengestimasi τ_f dan b. Bias lain berasal dari inersia drum yang diabaikan, tali mulur/selip, ketidaksejajaran poros, kuantisasi encoder, dan gesekan yang berubah terhadap temperatur.')

# Chapter VI tank
add_chapter(doc,'BAB VI. MEKANIKA FLUIDA - KASUS 1: TANGKI DIKURAS')
doc.add_heading('6.1 Rumusan kasus',level=2)
add_p(doc,'Tangki silinder terbuka berisi air dikuras melalui sebuah orifis tajam di bagian dasar. Tinggi muka air berubah terhadap waktu dan karena itu debit keluar tidak konstan. Tujuan analisis adalah menentukan tinggi air, debit sesaat, dan waktu pengosongan serta menguji pengaruh diameter tangki dan diameter outlet.')
add_fig(doc,'diagram_tangki_dikuras.png','Gambar 6.1. Skema tangki silinder dengan muka air h(t) dan debit keluar Q(t).',4.7)
h=doc.add_heading('6.2 Data dan asumsi',level=2); h.paragraph_format.page_break_before=True
add_table(doc,['Parameter','Nilai dasar','Catatan'],[
('Diameter tangki, D_t','1,00 m','Tangki silinder, penampang tetap'),('Diameter outlet, d_o','0,050 m','Orifis tajam'),('Tinggi awal, h₀','2,00 m','Diukur dari sumbu orifis'),('Koefisien debit, C_d','0,62','Asumsi model orifis tajam'),('Densitas air, ρ','998,2 kg/m³','Air sekitar 20 °C'),('Gravitasi, g','9,80665 m/s²','Konstan')],font=8.2)
add_p(doc,'Asumsi: tangki terbuka ke atmosfer; tekanan pada permukaan dan outlet sama dengan atmosfer; kecepatan permukaan jauh lebih kecil dibanding kecepatan jet; luas tangki tetap; fluida tak termampatkan; C_d konstan; rugi minor selain yang dirangkum C_d, pusaran, tegangan permukaan pada level sangat rendah, serta gesekan pipa hilir diabaikan. Model ini merupakan model dasar Torricelli, bukan simulasi rinci perpipaan.')
doc.add_heading('6.3 Penurunan persamaan',level=2)
add_p(doc,'Dari Bernoulli antara permukaan bebas dan titik outlet, dengan z₁ - z₂ = h, tekanan sama, dan V₁ ≈ 0:')
add_eq(doc,'v_ideal = √(2gh)')
add_p(doc,'Debit nyata ditulis menggunakan koefisien debit dan luas orifis A_o:')
add_eq(doc,'Q = C_d A_o √(2gh),       A_o = π d_o²/4')
add_p(doc,'Kontinuitas pada tangki dengan luas A_t memberi:')
add_eq(doc,'A_t dh/dt = -C_d A_o √(2gh)')
add_p(doc,'Pemisahan variabel dan integrasi dari h₀ pada t = 0 menghasilkan tinggi dan waktu pengosongan:')
add_eq(doc,'h(t) = [√h₀ - (C_d A_o/A_t) √(g/2) t]²')
add_eq(doc,'t_kosong = (A_t/A_o) √(2h₀/g) / C_d')
doc.add_heading('6.4 Hasil kondisi dasar',level=2)
tank=RES['fluid_case_1_tank_drain']
add_table(doc,['Besaran','Hasil'],[
('Luas penampang tangki A_t','0,78540 m²'),('Luas outlet A_o','0,0019635 m²'),('Volume awal','1,5708 m³ (sekitar 1571 L)'),('Debit awal Q₀','0,007625 m³/s = 7,625 L/s'),('Waktu pengosongan','412,04 s = 6,867 menit')],font=8.7)
add_p(doc,'Debit paling besar pada awal pengurasan karena head awal paling tinggi. Ketika permukaan turun, head dan debit berkurang. Model memprediksi tinggi air mencapai nol pada waktu kosong 412,04 s. Pada sistem nyata, kondisi dekat outlet dapat dipengaruhi bentuk dasar tangki, pusaran, entrainment udara, geometri pipa, dan head sisa; semua itu belum dimasukkan.')
h=doc.add_heading('6.5 Eksperimen numerik',level=2); h.paragraph_format.page_break_before=True
add_table(doc,['D_outlet (mm)','Q₀ (L/s)','Waktu kosong (menit)'],[
('40','4,880','10,730'),('50','7,625','6,867'),('60','10,979','4,769')],font=8.7)
add_table(doc,['D_tangki (m)','Waktu kosong (menit)'],[
('0,8','4,395'),('1,0','6,867'),('1,2','9,889')],font=8.7)
add_fig(doc,'fluida_tangki_h_vs_t.png','Gambar 6.2. Tinggi muka air terhadap waktu untuk tiga diameter outlet.',5.3)
add_fig(doc,'fluida_tangki_Q_vs_t.png','Gambar 6.3. Debit menurun selama tangki dikuras dan lebih tinggi untuk outlet lebih besar.',5.3)
add_fig(doc,'fluida_tangki_tempty_vs_d.png','Gambar 6.4. Waktu pengosongan berkurang tajam saat diameter outlet bertambah.',5.8)
add_p(doc,'Untuk tangki dan head awal yang sama, A_o sebanding dengan d_o² sehingga t_kosong berbanding terbalik dengan d_o². Menaikkan diameter outlet dari 40 menjadi 60 mm menurunkan waktu pengosongan dari 10,73 menjadi 4,77 menit. Untuk diameter outlet tetap, waktu pengosongan sebanding luas tangki, sehingga tangki dengan diameter lebih besar membutuhkan waktu lebih lama.')
doc.add_heading('6.6 Instrumentasi dan batas penerapan',level=2)
add_p(doc,'Level air dapat dipantau menggunakan sensor ultrasonik non-kontak atau pressure transmitter hidrostatik pada bagian bawah tangki. Debit dapat diperiksa menggunakan flowmeter elektromagnetik (jika air cukup konduktif) atau flowmeter turbin. Data level dan debit dikirim melalui sinyal 4-20 mA atau pulsa ke PLC/DAQ. Sensor level perlu dikalibrasi terhadap tinggi aktual; busa, turbulensi, gelombang, dan perubahan posisi sensor dapat memengaruhi pembacaan. Model ideal paling sesuai untuk tangki berpenampang tetap, outlet pendek dan tajam, serta head yang cukup besar dibanding diameter orifis.')

# Chapter VII falling ball
add_chapter(doc,'BAB VII. MEKANIKA FLUIDA - KASUS 2: VISKOMETER BOLA JATUH')
doc.add_heading('7.1 Rumusan kasus',level=2)
add_p(doc,'Sebuah bola baja dijatuhkan di dalam tabung transparan berisi gliserol. Waktu yang dibutuhkan bola untuk melewati dua marka diketahui. Dari kecepatan jatuh terminal, diameter dan densitas bola, serta densitas fluida, viskositas gliserol dihitung menggunakan hukum Stokes. Kasus ini juga mengevaluasi koreksi dinding tabung agar tahanan fluida yang meningkat akibat dinding tidak disalahartikan sebagai viskositas intrinsik yang lebih tinggi.')
add_fig(doc,'diagram_viskometer_bola.png','Gambar 7.1. Skema viskometer bola jatuh dengan jarak ukur 0,20 m.',4.7)
doc.add_heading('7.2 Data dan asumsi',level=2)
add_table(doc,['Parameter','Nilai dasar','Asal / catatan'],[
('Densitas gliserol, ρ_f','1260 kg/m³','Gliserol murni pada 20 °C [7]'),('Viskositas acuan, μ_ref','1,490 Pa s','Gliserol murni pada 20 °C [7]'),('Densitas bola baja, ρ_s','7850 kg/m³','Asumsi material baja'),('Diameter bola, d','2,00 mm','Rancangan'),('Diameter dalam tabung, D','50,0 mm','Rancangan; d/D = 0,04'),('Jarak ukur, L','0,200 m','Jarak dua marka'),('Temperatur','20,0 °C','Perlu dikendalikan'),('Gravitasi, g','9,80665 m/s²','Konstan')],font=8.5)
add_p(doc,'Gliserol murni pada 20 °C dilaporkan memiliki densitas sekitar 1260 kg/m³ dan viskositas sekitar 1,490 Pa s. Nilai viskositas gliserol sangat sensitif terhadap temperatur; sumber eksperimen Andreini et al. menyatakan kenaikan 1 °C dapat menurunkan viskositas gliserol sekitar 65 mPa s. Oleh sebab itu, suhu sampel harus dicatat dan dikendalikan, misalnya 20,0 ± 0,1 °C [7].')
doc.add_heading('7.3 Penurunan hukum Stokes',level=2)
add_p(doc,'Pada kecepatan terminal, gaya berat bola sama dengan gaya apung ditambah gaya hambat viskos. Volume bola adalah V = πd³/6 dan gaya hambat Stokes F_D = 3πμdv. Maka:')
add_eq(doc,'(ρ_s - ρ_f) (πd³/6) g = 3π μ d v_t')
add_eq(doc,'μ = d² (ρ_s - ρ_f) g / (18 v_t)')
add_p(doc,'Bola bergerak di dalam tabung, bukan fluida tak berbatas. Untuk koreksi dinding, definisikan λ = d/D dan gunakan pendekatan Faxén [6]. Kecepatan bebas yang dikoreksi dinding adalah v_∞ = v_ukur/F_w. Karena itu, viskositas hasil koreksi adalah:')
add_eq(doc,'F_w = 1 - 2,10444λ + 2,08877λ³ - 0,94813λ⁵')
add_eq(doc,'v_∞ = (L/t)/F_w       ;       μ = F_w d² (ρ_s - ρ_f) g t/(18L)')
add_p(doc,'Bilangan Reynolds berdasarkan kecepatan terminal dipakai untuk memeriksa rezim creeping-flow: Re = ρ_f v_∞ d/μ. Nilai Re harus jauh lebih kecil dari satu agar hukum Stokes layak. NIST juga mengingatkan bahwa ketidakpastian terbesar sering berasal dari pengukuran kecepatan, dan merekomendasikan rasio d/D kecil, bola konsisten, tabung vertikal, serta pengulangan pengujian [6].')
doc.add_heading('7.4 Hasil kondisi dasar',level=2)
ball=RES['fluid_case_2_falling_ball_viscometer']
add_table(doc,['Besaran','Hasil'],[
('Rasio d/D','0,040'),('Faktor dinding F_w','0,91596'),('Kecepatan terminal tak berbatas (model)','0,009638 m/s'),('Kecepatan terukur di tabung (model)','0,008828 m/s'),('Waktu tempuh 0,20 m','22,654 s'),('Re berdasarkan v tak berbatas','0,01630'),('μ tanpa koreksi dinding','1,6267 Pa s'),('μ setelah koreksi Faxén','1,4900 Pa s'),('Galat tanpa koreksi dibanding acuan','+9,18%')],font=8.5)
add_p(doc,'Nilai μ terkoreksi sama dengan nilai acuan 1,490 Pa s karena perhitungan ini merupakan simulasi maju dan balik yang menggunakan parameter acuan yang sama. Ini adalah verifikasi konsistensi model, bukan klaim hasil eksperimen aktual. Jika pengukuran nyata dilakukan, μ akan dihitung dari waktu yang benar-benar terukur dan dapat berbeda dari nilai acuan.')
doc.add_heading('7.5 Variasi parameter dan analisis',level=2)
add_table(doc,['Diameter bola (mm)','Waktu jatuh (s)','Re','μ tanpa koreksi (Pa s)'],[
('1,5','39,373','0,00688','1,5903'),('2,0','22,654','0,01630','1,6267'),('2,5','14,838','0,03184','1,6647')],font=8.4)
add_table(doc,['Diameter tabung (mm)','d/D','F_w','μ tanpa koreksi (Pa s)','μ terkoreksi (Pa s)'],[
('40','0,0500','0,89504','1,6647','1,4900'),('50','0,0400','0,91596','1,6267','1,4900'),('60','0,0333','0,92993','1,6023','1,4900')],font=8.2)
add_fig(doc,'fluida_bola_waktu_vs_d.png','Gambar 7.2. Waktu jatuh berkurang ketika diameter bola diperbesar karena kecepatan Stokes meningkat kira-kira sebanding d².',5.8)
add_fig(doc,'fluida_bola_mu_vs_D.png','Gambar 7.3. Tanpa koreksi dinding, viskositas tampak terlalu tinggi; koreksi Faxén mengembalikan model ke nilai acuan.',5.8)
add_fig(doc,'fluida_bola_Re_vs_d.png','Gambar 7.4. Bilangan Reynolds meningkat dengan diameter bola, tetapi tetap di bawah 0,04 pada rentang simulasi.',5.8)
add_p(doc,'Peningkatan diameter bola memperbesar gaya berat efektif dan kecepatan terminal, sehingga waktu jatuh memendek. Namun Re juga meningkat. Perbesaran diameter tabung mengurangi efek dinding karena d/D menjadi lebih kecil; nilai viskositas yang dihitung tanpa koreksi mendekati nilai acuan, tetapi tetap menunjukkan bias. Desain dengan d/D ≤ 0,05 dan tabung tegak dipilih sebagai kompromi praktis [6].')
doc.add_heading('7.6 Instrumentasi, uncertainty, dan batas validasi',level=2)
add_p(doc,'Waktu jatuh dapat diperoleh dari dua photogate, kamera dengan pelacakan posisi, atau sensor optik yang mendeteksi bola pada dua marka. Diameter bola diukur menggunakan mikrometer; diameter dalam tabung memakai bore gauge atau spesifikasi tabung yang diverifikasi; temperatur diukur dengan RTD/termometer terkalibrasi. Rantai ukur: bola jatuh → photogate/kamera → pencatat waktu/DAQ → kecepatan L/t → koreksi dinding → estimasi μ.')
add_p(doc,'Sumber ketidakpastian utama adalah waktu lintasan, diameter bola (karena μ sebanding d²), densitas material dan fluida, diameter tabung (melalui F_w), serta temperatur gliserol. Selain itu, bola harus sudah mencapai kecepatan terminal sebelum memasuki marka pertama. Efek ujung tabung, eksentrisitas bola, gelembung, kontaminasi gliserol oleh air, dan ketidakidealan bola belum dimodelkan secara rinci.')

# Chapter VIII verification/instrumentation
h=doc.add_heading('BAB VIII. KAITAN INSTRUMENTASI DAN VERIFIKASI',level=1); h.paragraph_format.page_break_before=True
doc.add_heading('8.1 Ringkasan rantai pengukuran',level=2)
add_table(doc,['Kasus','Sensor utama','Besaran akuisisi','Besaran hasil olah','Potensi bias'],[
('Spiderwheel','2 photogate + inclinometer','Waktu lintasan, panjang, tinggi','a, v, α, I','Pelepasan tidak serempak, selip, radius poros'),
('Piringan + massa','Encoder inkremental; opsional load cell','Pulsa A/B, massa/gaya','θ, ω, α, I_est','Kuantisasi, gesekan poros, tali mulur'),
('Tangki dikuras','Sensor level ultrasonik/pressure; flowmeter','h(t), Q(t), tekanan','Debit, t kosong, C_d efektif','Gelombang, busa, rugi fitting, C_d berubah'),
('Viskometer bola','Photogate/kamera; RTD; mikrometer','t, L, d, D, T','v_t, Re, μ','Kecepatan terminal, dinding, temperatur, diameter')],widths=[0.8,1.35,1.25,1.1,1.8],font=7.4)
doc.add_heading('8.2 Hasil pemeriksaan numerik',level=2)
checks=DATA['checks']
add_table(doc,['Pemeriksaan','Nilai / hasil','Interpretasi'],[
('Spiderwheel: residu energi','-3,6 × 10⁻¹⁵ J','Energi potensial dan jumlah energi kinetik cocok hingga pembulatan.'),
('Spiderwheel: μ_s asumsi / μ_s minimum','0,40 / 0,2916','Kondisi dasar memenuhi syarat tanpa selip di dalam model.'),
('Piringan: residu neraca energi','-9,5 × 10⁻¹¹ J','Energi gravitasi terurai menjadi energi kinetik dan disipasi model.'),
('Piringan: RK4 vs analitik posisi','4,4 × 10⁻¹⁵ relatif','Integrasi numerik sangat dekat dengan solusi tertutup.'),
('Piringan: RK4 vs analitik ω','2,9 × 10⁻¹⁵ relatif','Kecepatan sudut terintegrasi konsisten.'),
('Tangki: RK4 vs analitik h(t)','1,5 × 10⁻¹⁵ relatif','Integrasi persamaan level cocok pada titik uji.'),
('Viskometer: Re','0,0163','Re sangat kecil; asumsi Stokes didukung untuk parameter model.'),
('Viskometer: μ setelah koreksi','1,490 Pa s','Model maju-balik mengembalikan nilai referensi secara konsisten.')],font=8.1)
add_p(doc,'Pemeriksaan numerik di atas menguji konsistensi persamaan dan implementasi kode. Pemeriksaan tersebut belum merupakan validasi eksperimen. Validasi fisik memerlukan pengukuran aktual, kalibrasi instrumen, pengulangan, anggaran ketidakpastian, serta perbandingan dengan model pada kondisi operasi yang sama.')
doc.add_heading('8.3 Batas validasi keseluruhan',level=2)
for x in [
'Parameter yang berasal dari artikel Mears memiliki jejak sumber yang jelas; radius poros 0,0250 m adalah asumsi rancangan karena tidak dilaporkan eksplisit dan perlu diukur pada benda fisik. Model hub + massa titik menyederhanakan kontribusi spoke.',
'Kasus katrol menganggap jari-jari drum konstan dan tali tidak selip; inersia drum dan kekakuan tali belum dimasukkan.',
'Kasus tangki menggunakan C_d tetap dan model orifis ideal; model tidak mencakup pipa panjang, fitting, perubahan geometri, pusaran dan efek permukaan pada head kecil.',
'Kasus viskometer menganggap gliserol Newtonian homogen pada suhu terkontrol; koreksi yang dipakai adalah Faxén untuk rasio d/D kecil. Efek ujung dan eksentrisitas belum dihitung.',
'Seluruh tabel dan grafik dihasilkan secara sintetis dari persamaan; bukan pengukuran dari alat fisik.']:
    add_bullet(doc,x)

# Chapter IX
add_chapter(doc,'BAB IX. KESIMPULAN DAN SARAN')
add_p(doc,'Pada studi Spiderwheel, pemindahan massa menjauhi poros meningkatkan momen inersia dan menurunkan kecepatan akhir. Untuk posisi dasar 0,196 m, diperoleh I = 0,2091 kg m², a = 0,06118 m/s², dan v akhir = 0,35845 m/s. Batas gesek statis minimum 0,2916 masih lebih kecil dari nilai asumsi 0,40.')
add_p(doc,'Pada studi piringan yang digerakkan massa gantung, gesekan Coulomb dan viskos menyebabkan percepatan sudut berkurang selama gerak. Pada kondisi dasar, massa turun 0,80 m dalam 4,802 s. Estimasi inersia yang mengabaikan rugi poros menghasilkan bias positif 12,27%, sehingga karakterisasi gesekan perlu dilakukan sebelum identifikasi I.')
add_p(doc,'Pada tangki silinder, model Torricelli dengan C_d = 0,62 memperkirakan debit awal 7,625 L/s dan waktu kosong 6,867 menit untuk D_t = 1,0 m, d_o = 50 mm, dan h₀ = 2,0 m. Diameter outlet yang lebih besar memperpendek waktu pengosongan secara kuadratik; diameter tangki yang lebih besar memperpanjang waktu.')
add_p(doc,'Pada viskometer bola jatuh, bola baja 2 mm dalam tabung 50 mm menghasilkan waktu simulasi 22,654 s untuk jarak 0,20 m. Bilangan Reynolds model sebesar 0,0163 mendukung pendekatan Stokes. Tanpa koreksi dinding, estimasi μ terlalu tinggi 9,18%; dengan koreksi Faxén, model menghasilkan 1,490 Pa s, sama dengan nilai acuan yang dipakai dalam simulasi.')
add_p(doc,'Saran: ukur semua dimensi alat secara langsung, kendalikan temperatur gliserol, lakukan pengulangan pengukuran, kalibrasi sensor, dan bangun anggaran ketidakpastian sebelum menyimpulkan performa alat. Untuk tangki nyata, ukur C_d atau identifikasi rugi sistem; untuk katrol, ukur τ_f dan b menggunakan uji perlambatan bebas.')

# References
add_chapter(doc,'DAFTAR PUSTAKA')
refs=[
'[1] M. Mears, “The Spiderwheel - a new apparatus to demonstrate energy conservation and moment of inertia,” American Journal of Physics, vol. 83, no. 9, pp. 817-820, 2015. doi: 10.1119/1.4927435. Naskah penulis tersedia melalui White Rose Research Online.',
'[2] W. Moebs, S. J. Ling, and J. Sanny, University Physics Volume 1. Houston, TX: OpenStax, 2016, bagian rolling motion.',
'[3] F. M. White, Fluid Mechanics, 8th ed. New York: McGraw-Hill Education, 2016.',
'[4] Y. A. Çengel and J. M. Cimbala, Fluid Mechanics: Fundamentals and Applications, 4th ed. New York: McGraw-Hill Education, 2018.',
'[5] J. F. Price, “Draining a Tank,” in Topics in Fluid Dynamics, MIT OpenCourseWare, Fall 2024, appendix. Available: https://ocw.mit.edu/courses/res-12-001-topics-in-fluid-dynamics-fall-2024/.',
'[6] D. Tomida and C. Yokoyama, “Falling Body Viscometer Developments: Small Spheres,” in Experimental Thermodynamics, Vol. IX: Advances in Transport Properties of Fluids, M. J. Assael et al., Eds. Royal Society of Chemistry, 2014, ch. 4, pp. 103-106.',
'[7] N. Andreini, G. Epely-Chauvin, and C. Ancey, “Internal dynamics of Newtonian and viscoplastic fluid avalanches down a sloping bed,” Physics of Fluids, vol. 24, 053101, 2012. doi: 10.1063/1.4718018.',
'[8] A. A. H. Pádua et al., “Viscometers,” in Experimental Thermodynamics, Vol. IX: Advances in Transport Properties of Fluids, M. J. Assael et al., Eds. Royal Society of Chemistry, 2014, ch. 4.',
]
for r in refs: add_p(doc,r,size=9.6,space_after=5)

add_p(doc,'Berkas Python, README, tabel CSV, dan grafik simulasi disertakan dalam paket pendamping; petunjuk instalasi serta eksekusi ulang terdapat pada README.txt.',size=9.6,space_after=4)

out=ROOT/'laporan'/'Laporan_Fisika_Terapan_Rotasi_dan_Mekanika_Fluida.docx'
doc.save(out)
print('saved',out)

# ---------- Standalone fluid material ----------
mat=Document(); setup_doc(mat,'MATERI MEKANIKA FLUIDA','Materi pendamping - Desember 2026')
cover(mat,'MATERI MEKANIKA FLUIDA','TANGKI DIKURAS DAN VISKOMETER BOLA JATUH',top_label='MATERI PENDAMPING')
add_chapter(mat,'PENGANTAR')
add_p(mat,'Materi ini membahas dua penerapan mekanika fluida dalam konteks Teknik Instrumentasi: pengosongan tangki melalui orifis dan pengukuran viskositas dengan bola jatuh. Fokusnya adalah memahami makna besaran, menurunkan persamaan, melakukan hitungan dengan satuan SI, membaca tren grafik, dan mengidentifikasi alat ukur serta sumber ketidakpastian.')
add_p(mat,'Semua nilai dalam contoh hitungan adalah parameter studi kasus. Nilai gliserol diambil sebagai referensi literatur pada 20 °C; hasil perhitungan balik viskometer adalah verifikasi model, bukan data uji fisik.',italic=True,size=10)
add_chapter(mat,'1. BESARAN DASAR MEKANIKA FLUIDA')
add_table(mat,['Besaran','Simbol','Satuan SI','Makna'],[
('Massa jenis','ρ','kg/m³','Massa per satuan volume.'),('Viskositas dinamis','μ','Pa s','Ukuran tahanan fluida terhadap deformasi geser.'),('Viskositas kinematis','ν = μ/ρ','m²/s','Viskositas dinamis dibagi massa jenis.'),('Tekanan','p','Pa','Gaya normal per satuan luas.'),('Debit volumetrik','Q','m³/s','Volume yang melewati penampang setiap satuan waktu.'),('Kecepatan rata-rata','V','m/s','Debit dibagi luas penampang.'),('Bilangan Reynolds','Re','-','Perbandingan efek inersia terhadap viskositas.')],font=8.7)
add_eq(mat,'Q = A V       ;       ν = μ/ρ       ;       Re = ρ V D/μ')
add_p(mat,'Untuk air sekitar 20 °C, nilai acuan yang sering digunakan adalah ρ ≈ 998 kg/m³ dan μ ≈ 1,0 × 10⁻³ Pa s. Untuk gliserol murni pada 20 °C, literatur eksperimen melaporkan ρ ≈ 1260 kg/m³ dan μ ≈ 1,490 Pa s [3]. Sifat fluida bergantung temperatur; karena itu, temperatur harus dicatat bersama hasil pengukuran.')
add_chapter(mat,'2. STUDI KASUS A - PENGURASAN TANGKI')
add_p(mat,'2.1 Gambaran fisis. Tangki silinder terbuka mengalirkan air melalui lubang pada bagian bawah. Gaya pendorong aliran berasal dari beda tekanan hidrostatik akibat tinggi muka air di atas outlet. Saat air turun, head h semakin kecil sehingga kecepatan jet dan debit juga semakin kecil.')
add_fig(mat,'diagram_tangki_dikuras.png','Gambar 2.1. Tangki silinder dengan head h(t) dan debit outlet Q(t).',4.7)
add_p(mat,'2.2 Persamaan Torricelli. Terapkan Bernoulli antara permukaan bebas dan outlet. Tekanan pada kedua lokasi sama-sama atmosfer; kecepatan permukaan dapat diabaikan karena luas tangki jauh lebih besar dari luas outlet. Selisih elevasi adalah h.')
add_eq(mat,'v_ideal = √(2 g h)')
add_p(mat,'Debit nyata menggunakan koefisien debit C_d untuk merangkum kontraksi jet dan rugi lokal outlet:')
add_eq(mat,'Q = C_d A_o √(2 g h),       A_o = π d_o²/4')
add_p(mat,'2.3 Neraca volume. Volume air dalam tangki silinder V_t = A_t h. Karena debit keluar mengurangi volume:')
add_eq(mat,'dV_t/dt = A_t dh/dt = -Q')
add_eq(mat,'dh/dt = -(C_d A_o/A_t) √(2 g h)')
add_p(mat,'Pisahkan variabel dan integralkan dari h = h₀ saat t = 0:')
add_eq(mat,'∫(dh/√h) = -(C_d A_o/A_t) √(2g) ∫dt')
add_eq(mat,'2(√h - √h₀) = -(C_d A_o/A_t) √(2g) t')
add_p(mat,'Sehingga tinggi air dan waktu sampai kosong adalah:')
add_eq(mat,'h(t) = [√h₀ - (C_d A_o/A_t) √(g/2) t]²')
add_eq(mat,'t_kosong = (A_t/A_o) √(2 h₀/g) / C_d')
add_p(mat,'2.4 Contoh hitungan. Gunakan D_t = 1,00 m; d_o = 0,050 m; h₀ = 2,00 m; C_d = 0,62; g = 9,80665 m/s². Luas tangki A_t = πD_t²/4 = 0,78540 m² dan luas outlet A_o = πd_o²/4 = 0,0019635 m². Volume awal = A_t h₀ = 1,5708 m³.')
add_eq(mat,'Q₀ = 0,62 × 0,0019635 × √(2 × 9,80665 × 2) = 0,007625 m³/s')
add_eq(mat,'t_kosong = (0,78540/0,0019635) × √(4/9,80665) / 0,62 = 412,04 s = 6,87 menit')
add_p(mat,'Makna hasil: debit awal sekitar 7,63 L/s, lalu menurun mengikuti akar tinggi h. Waktu kosong bertambah jika luas tangki membesar dan menurun jika diameter outlet membesar.')
mat.add_heading('2.5 Eksperimen numerik dan interpretasi',level=2)
add_table(mat,['Diameter outlet','Debit awal','Waktu kosong'],[
('40 mm','4,88 L/s','10,73 menit'),('50 mm','7,63 L/s','6,87 menit'),('60 mm','10,98 L/s','4,77 menit')],font=8.7)
add_fig(mat,'fluida_tangki_h_vs_t.png','Gambar 2.2. Tinggi muka air turun lebih cepat untuk diameter outlet lebih besar.',5.8)
add_fig(mat,'fluida_tangki_Q_vs_t.png','Gambar 2.3. Debit berkurang karena head menurun.',5.8)
add_fig(mat,'fluida_tangki_tempty_vs_d.png','Gambar 2.4. Waktu pengosongan berbanding terbalik dengan kuadrat diameter outlet.',5.8)
add_p(mat,'Untuk C_d, h₀, dan tangki tetap, A_o ∝ d_o² sehingga t_kosong ∝ 1/d_o². Ini menjelaskan mengapa kenaikan diameter outlet memiliki pengaruh kuat terhadap waktu drainase. Pada model sederhana ini, massa jenis air tidak muncul secara eksplisit karena saling menghilangkan pada Bernoulli; tetapi massa jenis tetap penting jika tekanan dan gaya ingin dihitung.')
mat.add_heading('2.6 Instrumen yang dapat digunakan',level=2)
add_table(mat,['Besaran','Sensor / alat','Pertimbangan'],[
('Level h(t)','Ultrasonic level sensor atau pressure transmitter hidrostatik','Ultrasonik non-kontak; pressure transmitter memerlukan densitas fluida dan tap yang benar.'),('Debit Q(t)','Flowmeter elektromagnetik atau turbin','Pilih sesuai konduktivitas, rentang debit, dan kehilangan tekanan.'),('Temperatur','RTD Pt100 atau termometer terkalibrasi','Diperlukan untuk sifat fluida dan kompensasi.'),('Akuisisi','PLC/DAQ','Logging level, debit, dan waktu pada interval tetap.')],font=8.4)
add_p(mat,'Keterbatasan: C_d konstan adalah pendekatan. Tangki nyata dapat memiliki pipa outlet panjang, katup, elbow, perubahan penampang, pusaran, entrainment udara, dan sisa head di atas dasar. Jika semua itu dominan, model Torricelli sederhana perlu diperluas dengan rugi head atau koefisien aliran teridentifikasi eksperimen.')
add_chapter(mat,'3. STUDI KASUS B - VISKOMETER BOLA JATUH')
add_p(mat,'3.1 Prinsip alat. Bola dengan densitas lebih besar dari fluida dijatuhkan di dalam tabung berisi sampel. Bola mula-mula mengalami percepatan, lalu mendekati kecepatan terminal ketika gaya berat efektif seimbang dengan gaya hambat fluida. Kecepatan terminal menjadi dasar estimasi viskositas.')
add_fig(mat,'diagram_viskometer_bola.png','Gambar 3.1. Tabung transparan dengan dua marka untuk mengukur waktu tempuh bola.',4.7)
add_p(mat,'3.2 Gaya pada bola. Volume bola V = πd³/6. Gaya berat W = ρ_s V g ke bawah, gaya apung B = ρ_f V g ke atas, dan pada rezim Stokes gaya hambat F_D = 3πμd v ke atas. Pada kondisi terminal:')
add_eq(mat,'W - B - F_D = 0')
add_eq(mat,'(ρ_s - ρ_f)(πd³/6)g = 3π μ d v_t')
add_eq(mat,'μ = d²(ρ_s - ρ_f)g/(18 v_t)')
add_p(mat,'Jika jarak ukur antara dua marka L dan waktu jatuh t, maka v_ukur = L/t. Namun, dalam tabung dinding memperlambat bola. Faktor dinding Faxén untuk rasio λ = d/D kecil:')
add_eq(mat,'F_w = 1 - 2,10444λ + 2,08877λ³ - 0,94813λ⁵')
add_eq(mat,'v_∞ = v_ukur/F_w       ;       μ = F_w d²(ρ_s - ρ_f)g/(18v_ukur)')
add_p(mat,'Koreksi dinding diperlukan karena jika digunakan kecepatan terukur tanpa koreksi, bola tampak lebih lambat dan viskositas yang dihitung menjadi terlalu tinggi. NIST merinci persamaan Stokes, koreksi Faxén dan pentingnya Reynolds kecil; pengukuran kecepatan dan diameter bola merupakan sumber ketidakpastian penting [2].')
mat.add_heading('3.3 Contoh hitungan dengan gliserol',level=2)
add_table(mat,['Parameter','Nilai'],[
('ρ gliserol','1260 kg/m³'),('μ acuan gliserol','1,490 Pa s pada 20 °C'),('ρ bola baja (asumsi)','7850 kg/m³'),('d bola','2,00 mm'),('D tabung','50,0 mm'),('L marka','0,200 m'),('d/D','0,040')],font=8.6)
add_p(mat,'Untuk parameter tersebut, faktor dinding F_w = 0,91596. Kecepatan terminal tak berbatas yang diprediksi hukum Stokes adalah 0,009638 m/s, sedangkan kecepatan yang teramati dalam tabung menjadi sekitar 0,008828 m/s. Waktu tempuh 0,20 m adalah sekitar 22,654 s. Bilangan Reynolds partikel sekitar 0,0163, jauh di bawah satu.')
add_eq(mat,'μ_tanpa koreksi = 1,6267 Pa s  (bias +9,18%)')
add_eq(mat,'μ_dengan koreksi Faxén = 1,4900 Pa s')
add_p(mat,'Hasil koreksi sama dengan μ acuan karena ini simulasi yang dibuat dari nilai acuan yang sama. Pengujian laboratorium akan memakai waktu dan temperatur terukur, sehingga hasilnya tidak harus sama persis.')
mat.add_heading('3.4 Variasi dan interpretasi',level=2)
add_table(mat,['d bola (mm)','Waktu jatuh (s)','Re'],[
('1,5','39,373','0,00688'),('2,0','22,654','0,01630'),('2,5','14,838','0,03184')],font=8.7)
add_fig(mat,'fluida_bola_waktu_vs_d.png','Gambar 3.2. Diameter bola lebih besar menyebabkan waktu jatuh lebih singkat.',5.8)
add_fig(mat,'fluida_bola_faxen_vs_D.png','Gambar 3.3. Tabung yang lebih lebar mengurangi efek dinding.',5.8)
add_fig(mat,'fluida_bola_mu_vs_D.png','Gambar 3.4. Hasil tanpa koreksi dinding lebih besar daripada nilai acuan.',5.8)
add_p(mat,'Diameter bola yang lebih besar meningkatkan kecepatan terminal kira-kira sebanding d², tetapi juga meningkatkan Re. Untuk itu ukuran bola tidak boleh diperbesar tanpa memeriksa asumsi creeping-flow. Tabung lebih lebar menurunkan rasio d/D sehingga koreksi dinding mendekati satu. Sumber NIST menyarankan rasio d/D sekitar 0,05 atau lebih kecil dan tabung terpasang vertikal [2].')
mat.add_heading('3.5 Temperatur, ketidakpastian, dan prosedur pengukuran',level=2)
for x in [
'Kendalikan suhu sampel dan catat suhu setiap pengulangan. Gliserol sangat sensitif terhadap air yang terserap dan perubahan suhu [3].',
'Ukur diameter bola di beberapa orientasi menggunakan mikrometer; gunakan bola yang bulat, bersih, dan permukaannya baik.',
'Ukur diameter dalam tabung; pastikan tabung vertikal dan bola jatuh mendekati sumbu tabung.',
'Beri jarak awal agar bola mencapai kecepatan terminal sebelum melewati marka pertama.',
'Gunakan dua photogate atau kamera untuk mencatat waktu; lakukan beberapa pengulangan dan gunakan rata-rata serta simpangan baku.',
'Hitung v = L/t, Re, faktor Faxén, dan μ. Laporkan juga parameter, suhu, dimensi, dan ketidakpastian.'
]: add_num(mat,x)
add_p(mat,'Sebagai pendekatan propagasi ketidakpastian, karena μ ∝ d²t/L, kontribusi relatif diameter muncul dengan faktor dua. Secara sederhana, u_r(μ) dapat diperkirakan dari kombinasi relatif u_r(ρ_s-ρ_f), 2u(d)/d, u(t)/t, u(L)/L, dan kontribusi ketidakpastian F_w serta temperatur. Untuk pelaporan formal, gunakan propagasi ketidakpastian yang sesuai dan jangan mengabaikan korelasi antarbesaran.')
add_chapter(mat,'4. RANGKUMAN PERBANDINGAN KEDUA STUDI FLUIDA')
add_table(mat,['Aspek','Tangki dikuras','Viskometer bola jatuh'],[
('Tujuan','Memperkirakan debit dan waktu pengosongan','Mengestimasi viskositas fluida'),
('Besaran utama','h(t), Q(t), C_d','v_t, d, D, ρ_s, ρ_f, μ'),
('Hukum fisika','Bernoulli/Torricelli + kontinuitas','Gaya berat-apung + drag Stokes'),
('Sensor','Level sensor dan flowmeter','Photogate/kamera, RTD, mikrometer'),
('Koreksi penting','Koefisien debit dan rugi outlet','Koreksi dinding Faxén, Re, temperatur'),
('Batas utama','Geometri dan rugi sistem nyata','Terminal velocity, Newtonian, Re kecil')],font=8.4)
add_chapter(mat,'5. LATIHAN PEMAHAMAN')
for i,x in enumerate([
'Tangki dengan diameter 1,0 m, head awal 2,0 m, dan outlet 50 mm memiliki waktu kosong 6,87 menit. Prediksi perubahan waktu jika outlet diperbesar menjadi 60 mm. Mengapa ketergantungannya bukan linear terhadap diameter?',
'Mengapa debit tangki berkurang selama permukaan air turun walaupun diameter outlet tidak berubah?',
'Apa yang dimaksud kecepatan terminal pada viskometer bola jatuh? Mengapa marka pertama tidak boleh diletakkan terlalu dekat dengan titik pelepasan bola?',
'Mengapa hasil μ tanpa koreksi dinding lebih tinggi? Jelaskan pengaruh rasio d/D.',
'Jika temperatur gliserol naik, apa yang terjadi pada viskositas dan waktu jatuh bola? Jelaskan dengan konsep gaya hambat.'
], start=1):
    p=mat.add_paragraph(); p.paragraph_format.space_after=Pt(3); p.paragraph_format.left_indent=Cm(0.6); p.paragraph_format.first_line_indent=Cm(-0.5)
    r=p.add_run(f'{i}.  {x}'); set_run_font(r,10.5)
add_chapter(mat,'DAFTAR PUSTAKA')
for r in [
'[1] J. F. Price, “Draining a Tank,” in Topics in Fluid Dynamics, MIT OpenCourseWare, Fall 2024, appendix. Available: https://ocw.mit.edu/courses/res-12-001-topics-in-fluid-dynamics-fall-2024/.',
'[2] D. Tomida and C. Yokoyama, “Falling Body Viscometer Developments: Small Spheres,” in Experimental Thermodynamics, Vol. IX: Advances in Transport Properties of Fluids, M. J. Assael et al., Eds. Royal Society of Chemistry, 2014, ch. 4, pp. 103-106.',
'[3] N. Andreini, G. Epely-Chauvin, and C. Ancey, “Internal dynamics of Newtonian and viscoplastic fluid avalanches down a sloping bed,” Physics of Fluids, vol. 24, 053101, 2012. doi: 10.1063/1.4718018.',
'[4] F. M. White, Fluid Mechanics, 8th ed. New York: McGraw-Hill Education, 2016.',
'[5] Y. A. Çengel and J. M. Cimbala, Fluid Mechanics: Fundamentals and Applications, 4th ed. New York: McGraw-Hill Education, 2018.'
]: add_p(mat,r,size=9.6,space_after=5)

out2=ROOT/'materi'/'Materi_Mekanika_Fluida_Tangki_dan_Viskometer.docx'
mat.save(out2)
print('saved',out2)

#!/usr/bin/env python3
"""Simulasi Fisika Terapan: dua kasus rotasi dan dua kasus mekanika fluida.

Semua parameter dasar dapat diubah pada bagian PARAMETER di bawah.
Skrip membuat tabel CSV, grafik PNG, dan ringkasan JSON.

Catatan: ini simulasi berbasis model, bukan rekaman pengukuran laboratorium.
"""
from __future__ import annotations

import csv
import json
import math
from pathlib import Path

import numpy as np
import matplotlib
matplotlib.use("Agg")  # memastikan ekspor grafik berjalan tanpa GUI
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "hasil"
PLOTS = OUT / "grafik"
TABLES = OUT / "tabel"
for folder in (OUT, PLOTS, TABLES):
    folder.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# PARAMETER DASAR (SI)
# ---------------------------------------------------------------------------
g = 9.80665

# Rotasi K1: Spiderwheel berdasar Mears (2015)
MEARS = {
    "M_total_kg": 7.47,
    "m_slider_kg": 0.67349,
    "n_slider": 8,
    "m_hub_kg": 2.081,
    "r_hub_m": 0.0455,
    "r_axle_m": 0.0250,   # asumsi rancangan; Mears tidak melaporkan radius ini secara eksplisit
    "r_slider_m": [0.076, 0.106, 0.136, 0.166, 0.196, 0.226, 0.256, 0.286, 0.306],
    "run_m": 1.050,
    "drop_m": 0.300,
    "mu_s_assumed": 0.40,
}

# Rotasi K2: piringan + massa gantung + rugi poros
DISK = {
    "M_disk_kg": 1.00,
    "R_disk_m": 0.100,
    "r_drum_m": 0.020,
    "m_hang_kg": 0.100,
    "drop_m": 0.800,
    "tau_coulomb_Nm": 0.0010,
    "b_viscous_Nms": 0.0002,
}

# Fluida K1: pengurasan tangki silinder, outlet tajam
TANK = {
    "D_tank_m": 1.00,
    "d_orifice_m": 0.050,
    "h0_m": 2.00,
    "Cd": 0.62,
    "rho_water_kgm3": 998.2,
}

# Fluida K2: falling-ball viscometer, gliserol murni pada 20 C
BALL = {
    "rho_fluid_kgm3": 1260.0,
    "mu_reference_Pas": 1.490,
    "rho_ball_kgm3": 7850.0,
    "d_ball_m": 0.0020,
    "D_tube_m": 0.050,
    "timing_length_m": 0.200,
    "temperature_C": 20.0,
}


def write_csv(path: Path, rows: list[dict]) -> None:
    if not rows:
        return
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def savefig(name: str) -> None:
    plt.tight_layout()
    plt.savefig(PLOTS / name, dpi=180, bbox_inches="tight")
    plt.close()


def rk4_scalar(fun, y0: float, t0: float, t1: float, steps: int) -> float:
    """RK4 skalar untuk pemeriksaan independen terhadap solusi tertutup."""
    dt = (t1 - t0) / steps
    y = float(y0)
    t = float(t0)
    for _ in range(steps):
        k1 = fun(t, y)
        k2 = fun(t + 0.5 * dt, y + 0.5 * dt * k1)
        k3 = fun(t + 0.5 * dt, y + 0.5 * dt * k2)
        k4 = fun(t + dt, y + dt * k3)
        y += dt * (k1 + 2*k2 + 2*k3 + k4) / 6.0
        t += dt
    return y


def rk4_pair(fun, y0: tuple[float, float], t0: float, t1: float, steps: int) -> tuple[float, float]:
    """RK4 dua keadaan (posisi dan kecepatan sudut)."""
    dt = (t1 - t0) / steps
    y = np.array(y0, dtype=float)
    t = float(t0)
    for _ in range(steps):
        k1 = np.asarray(fun(t, y), dtype=float)
        k2 = np.asarray(fun(t + 0.5*dt, y + 0.5*dt*k1), dtype=float)
        k3 = np.asarray(fun(t + 0.5*dt, y + 0.5*dt*k2), dtype=float)
        k4 = np.asarray(fun(t + dt, y + dt*k3), dtype=float)
        y += dt * (k1 + 2*k2 + 2*k3 + k4) / 6.0
        t += dt
    return float(y[0]), float(y[1])


# ---------------------------------------------------------------------------
# KASUS ROTASI 1: SPIDERWHEEL (MODEL MASSA TITIK + HUB SILINDER)
# ---------------------------------------------------------------------------
def mears_case(r_slider: float) -> dict:
    M = MEARS["M_total_kg"]
    mg = MEARS["m_slider_kg"]
    n = MEARS["n_slider"]
    mh = MEARS["m_hub_kg"]
    rh = MEARS["r_hub_m"]
    R = MEARS["r_axle_m"]
    L = MEARS["run_m"]
    dh = MEARS["drop_m"]
    theta = math.asin(dh / L)
    I = n * mg * r_slider**2 + 0.5 * mh * rh**2
    a = g * math.sin(theta) / (1.0 + I / (M * R**2))
    v = math.sqrt(2.0 * a * L)
    t = math.sqrt(2.0 * L / a)
    alpha = a / R
    friction = I * a / R**2
    mu_min = I / (M * R**2 + I) * math.tan(theta)
    E_p = M * g * dh
    E_k = 0.5 * M * v**2 + 0.5 * I * (v / R)**2
    return {
        "r_slider_m": r_slider,
        "I_model_kgm2": I,
        "theta_deg": math.degrees(theta),
        "a_m_s2": a,
        "alpha_rad_s2": alpha,
        "v_end_m_s": v,
        "t_run_s": t,
        "friction_N": friction,
        "mu_s_min": mu_min,
        "mu_s_assumed": MEARS["mu_s_assumed"],
        "no_slip_margin": MEARS["mu_s_assumed"] / mu_min,
        "energy_residual_J": E_p - E_k,
    }


def run_rotation_case_1() -> tuple[dict, list[dict]]:
    rows = [mears_case(r) for r in MEARS["r_slider_m"]]
    baseline = mears_case(0.196)
    write_csv(TABLES / "rotasi_kasus1_spiderwheel.csv", rows)

    r = np.array([x["r_slider_m"] for x in rows])
    I = np.array([x["I_model_kgm2"] for x in rows])
    v = np.array([x["v_end_m_s"] for x in rows])
    mu = np.array([x["mu_s_min"] for x in rows])

    plt.figure(figsize=(7.2, 4.4))
    plt.plot(r, I, marker="o")
    plt.xlabel("Jari-jari posisi massa geser, r (m)")
    plt.ylabel("Momen inersia model, I (kg m²)")
    plt.title("Spiderwheel: momen inersia terhadap posisi massa")
    plt.grid(True, alpha=0.3)
    savefig("rotasi_k1_I_vs_r.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot(r, v, marker="o")
    plt.xlabel("Jari-jari posisi massa geser, r (m)")
    plt.ylabel("Kecepatan akhir, v (m/s)")
    plt.title("Spiderwheel: kecepatan translasi terhadap posisi massa")
    plt.grid(True, alpha=0.3)
    savefig("rotasi_k1_kecepatan_vs_r.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot(r, mu, marker="o", label="μs minimum")
    plt.axhline(MEARS["mu_s_assumed"], linestyle="--", label="μs asumsi")
    plt.xlabel("Jari-jari posisi massa geser, r (m)")
    plt.ylabel("Koefisien gesek statis")
    plt.title("Pemeriksaan kondisi menggelinding tanpa selip")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("rotasi_k1_batas_selip.png")
    return baseline, rows


# ---------------------------------------------------------------------------
# KASUS ROTASI 2: MASSA GANTUNG MEMUTAR PIRINGAN
# ---------------------------------------------------------------------------
def disk_fall(M_disk: float, m_hang: float) -> dict:
    I = 0.5 * M_disk * DISK["R_disk_m"]**2
    r = DISK["r_drum_m"]
    tau = DISK["tau_coulomb_Nm"]
    b = DISK["b_viscous_Nms"]
    h = DISK["drop_m"]
    J = I + m_hang * r**2
    drive = m_hang * g * r - tau
    if drive <= 0:
        raise ValueError("Torsi penggerak harus melebihi torsi gesek Coulomb.")
    if b > 0:
        omega_inf = drive / b
        def y_of_t(t: float) -> float:
            return r * omega_inf * (t - J / b * (1.0 - math.exp(-b * t / J)))
        lo, hi = 0.0, 1.0
        while y_of_t(hi) < h:
            hi *= 2.0
        for _ in range(100):
            mid = 0.5 * (lo + hi)
            if y_of_t(mid) < h:
                lo = mid
            else:
                hi = mid
        t_drop = 0.5 * (lo + hi)
        omega = omega_inf * (1.0 - math.exp(-b * t_drop / J))
        alpha_end = drive / J * math.exp(-b * t_drop / J)
        alpha0 = drive / J
        # Dissipasi viskos dihitung dengan integrasi trapesium dari b*omega(t)^2.
        ts = np.linspace(0.0, t_drop, 20001)
        ws = omega_inf * (1.0 - np.exp(-b * ts / J))
        E_visc = float(np.sum(0.5 * (b * ws[:-1]**2 + b * ws[1:]**2) * np.diff(ts)))
    else:
        alpha0 = drive / J
        t_drop = math.sqrt(2.0 * h / (r * alpha0))
        omega = alpha0 * t_drop
        alpha_end = alpha0
        E_visc = 0.0
    v_end = r * omega
    alpha_avg = 2.0 * h / (r * t_drop**2)
    # Estimasi naif dari percepatan rata-rata, dengan asumsi tidak ada gesekan poros.
    I_est_naive = m_hang * g * r / alpha_avg - m_hang * r**2
    bias = (I_est_naive - I) / I * 100.0
    tension_end = m_hang * (g - alpha_end * r)
    E_grav = m_hang * g * h
    E_kin = 0.5 * m_hang * v_end**2 + 0.5 * I * omega**2
    E_coulomb = tau * h / r
    residual = E_grav - E_kin - E_coulomb - E_visc
    return {
        "M_disk_kg": M_disk,
        "I_true_kgm2": I,
        "m_hang_kg": m_hang,
        "J_kgm2": J,
        "alpha0_rad_s2": alpha0,
        "alpha_end_rad_s2": alpha_end,
        "omega_end_rad_s": omega,
        "v_hang_end_m_s": v_end,
        "t_drop_s": t_drop,
        "tension_end_N": tension_end,
        "I_est_naive_kgm2": I_est_naive,
        "bias_naive_percent": bias,
        "E_gravity_J": E_grav,
        "E_kinetic_J": E_kin,
        "E_coulomb_J": E_coulomb,
        "E_viscous_J": E_visc,
        "energy_residual_J": residual,
    }


def run_rotation_case_2() -> tuple[dict, list[dict]]:
    baseline = disk_fall(DISK["M_disk_kg"], DISK["m_hang_kg"])
    rows = [disk_fall(Md, mh) for Md in [0.5, 1.0, 2.0] for mh in [0.05, 0.10, 0.20, 0.40]]
    write_csv(TABLES / "rotasi_kasus2_bias_gesek.csv", rows)

    # Bias terhadap massa gantung untuk tiga massa piringan.
    plt.figure(figsize=(7.2, 4.4))
    for Md in [0.5, 1.0, 2.0]:
        sub = [x for x in rows if x["M_disk_kg"] == Md]
        plt.plot([x["m_hang_kg"] for x in sub], [x["bias_naive_percent"] for x in sub], marker="o", label=f"M piringan = {Md:g} kg")
    plt.xlabel("Massa gantung (kg)")
    plt.ylabel("Bias estimasi I jika gesekan diabaikan (%)")
    plt.title("Pengaruh massa gantung dan massa piringan terhadap bias")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("rotasi_k2_bias.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.bar(["Energi gravitasi", "Energi kinetik", "Kerja gesek Coulomb", "Disipasi viskos"],
            [baseline["E_gravity_J"], baseline["E_kinetic_J"], baseline["E_coulomb_J"], baseline["E_viscous_J"]])
    plt.ylabel("Energi (J)")
    plt.title("Neraca energi sistem piringan dan massa gantung")
    plt.xticks(rotation=15, ha="right")
    plt.grid(True, axis="y", alpha=0.3)
    savefig("rotasi_k2_neraca_energi.png")
    return baseline, rows


# ---------------------------------------------------------------------------
# FLUIDA KASUS 1: TANGKI SILINDER DIKURAS
# ---------------------------------------------------------------------------
def tank_solution(D_tank: float, d_orifice: float, h0: float | None = None) -> dict:
    if h0 is None:
        h0 = TANK["h0_m"]
    A = math.pi * D_tank**2 / 4.0
    ao = math.pi * d_orifice**2 / 4.0
    Cd = TANK["Cd"]
    k = Cd * ao / A * math.sqrt(g / 2.0)
    t_empty = math.sqrt(h0) / k
    Q0 = Cd * ao * math.sqrt(2.0 * g * h0)
    return {"D_tank_m": D_tank, "d_orifice_m": d_orifice, "h0_m": h0,
            "A_tank_m2": A, "A_orifice_m2": ao, "Cd": Cd,
            "Q0_m3_s": Q0, "t_empty_s": t_empty, "t_empty_min": t_empty / 60.0,
            "V_initial_m3": A * h0}


def tank_h(t: np.ndarray | float, D_tank: float, d_orifice: float, h0: float | None = None) -> np.ndarray:
    if h0 is None:
        h0 = TANK["h0_m"]
    A = math.pi * D_tank**2 / 4.0
    ao = math.pi * d_orifice**2 / 4.0
    k = TANK["Cd"] * ao / A * math.sqrt(g / 2.0)
    return np.maximum(0.0, np.sqrt(h0) - k * np.asarray(t))**2


def run_tank_case() -> tuple[dict, list[dict]]:
    baseline = tank_solution(TANK["D_tank_m"], TANK["d_orifice_m"])
    rows = [tank_solution(D, TANK["d_orifice_m"]) for D in [0.8, 1.0, 1.2]]
    rows += [tank_solution(TANK["D_tank_m"], d) for d in [0.04, 0.05, 0.06]]
    write_csv(TABLES / "fluida_tangki_sweep.csv", rows)

    ds = [0.04, 0.05, 0.06]
    solutions = [tank_solution(TANK["D_tank_m"], d) for d in ds]
    tmax = max(x["t_empty_s"] for x in solutions)
    t = np.linspace(0.0, tmax, 500)

    plt.figure(figsize=(7.2, 4.4))
    for d in ds:
        plt.plot(t / 60.0, tank_h(t, TANK["D_tank_m"], d), label=f"d outlet = {d*1000:.0f} mm")
    plt.xlabel("Waktu (menit)")
    plt.ylabel("Tinggi muka air, h (m)")
    plt.title("Penurunan muka air untuk tiga diameter outlet")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("fluida_tangki_h_vs_t.png")

    plt.figure(figsize=(7.2, 4.4))
    for d in ds:
        sol = tank_solution(TANK["D_tank_m"], d)
        q = TANK["Cd"] * sol["A_orifice_m2"] * np.sqrt(2.0 * g * tank_h(t, TANK["D_tank_m"], d))
        plt.plot(t / 60.0, q * 1000.0, label=f"d outlet = {d*1000:.0f} mm")
    plt.xlabel("Waktu (menit)")
    plt.ylabel("Debit, Q (L/s)")
    plt.title("Debit keluar selama pengurasan tangki")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("fluida_tangki_Q_vs_t.png")

    plt.figure(figsize=(7.2, 4.4))
    dvals = np.array([0.035, 0.040, 0.045, 0.050, 0.055, 0.060, 0.065])
    times = [tank_solution(TANK["D_tank_m"], d)["t_empty_min"] for d in dvals]
    plt.plot(dvals * 1000.0, times, marker="o")
    plt.xlabel("Diameter outlet (mm)")
    plt.ylabel("Waktu pengosongan (menit)")
    plt.title("Pengaruh diameter outlet terhadap waktu pengosongan")
    plt.grid(True, alpha=0.3)
    savefig("fluida_tangki_tempty_vs_d.png")

    plt.figure(figsize=(7.2, 4.4))
    Dvals = np.array([0.7, 0.8, 0.9, 1.0, 1.1, 1.2, 1.3])
    times = [tank_solution(D, TANK["d_orifice_m"])["t_empty_min"] for D in Dvals]
    plt.plot(Dvals, times, marker="o")
    plt.xlabel("Diameter tangki (m)")
    plt.ylabel("Waktu pengosongan (menit)")
    plt.title("Pengaruh diameter tangki terhadap waktu pengosongan")
    plt.grid(True, alpha=0.3)
    savefig("fluida_tangki_tempty_vs_D.png")
    return baseline, rows


# ---------------------------------------------------------------------------
# FLUIDA KASUS 2: FALLING-BALL VISCOMETER
# ---------------------------------------------------------------------------
def faxen_wall_factor(d_ball: float, D_tube: float) -> float:
    lam = d_ball / D_tube
    return 1.0 - 2.10444 * lam + 2.08877 * lam**3 - 0.94813 * lam**5


def falling_ball(d_ball: float, D_tube: float) -> dict:
    rho_f = BALL["rho_fluid_kgm3"]
    rho_s = BALL["rho_ball_kgm3"]
    mu = BALL["mu_reference_Pas"]
    L = BALL["timing_length_m"]
    Fw = faxen_wall_factor(d_ball, D_tube)
    v_inf = (rho_s - rho_f) * g * d_ball**2 / (18.0 * mu)
    v_measured = Fw * v_inf
    t_fall = L / v_measured
    Re_inf = rho_f * v_inf * d_ball / mu
    Re_meas = rho_f * v_measured * d_ball / mu
    mu_uncorrected = (rho_s - rho_f) * g * d_ball**2 / (18.0 * v_measured)
    mu_corrected = Fw * mu_uncorrected
    return {
        "d_ball_mm": d_ball * 1000.0,
        "D_tube_mm": D_tube * 1000.0,
        "d_over_D": d_ball / D_tube,
        "Faxen_wall_factor": Fw,
        "v_unbounded_m_s": v_inf,
        "v_measured_m_s": v_measured,
        "fall_time_s": t_fall,
        "Re_unbounded": Re_inf,
        "Re_measured": Re_meas,
        "mu_uncorrected_Pas": mu_uncorrected,
        "mu_corrected_Pas": mu_corrected,
        "mu_reference_Pas": mu,
        "error_uncorrected_percent": (mu_uncorrected / mu - 1.0) * 100.0,
        "error_corrected_percent": (mu_corrected / mu - 1.0) * 100.0,
    }


def run_ball_case() -> tuple[dict, list[dict]]:
    baseline = falling_ball(BALL["d_ball_m"], BALL["D_tube_m"])
    rows_d = [falling_ball(d, BALL["D_tube_m"]) for d in [0.0015, 0.0020, 0.0025]]
    rows_D = [falling_ball(BALL["d_ball_m"], D) for D in [0.040, 0.050, 0.060]]
    write_csv(TABLES / "fluida_viskometer_variasi_bola.csv", rows_d)
    write_csv(TABLES / "fluida_viskometer_variasi_tabung.csv", rows_D)

    plt.figure(figsize=(7.2, 4.4))
    plt.plot([x["d_ball_mm"] for x in rows_d], [x["fall_time_s"] for x in rows_d], marker="o")
    plt.xlabel("Diameter bola (mm)")
    plt.ylabel("Waktu tempuh pada jarak 0,20 m (s)")
    plt.title("Pengaruh diameter bola terhadap waktu jatuh")
    plt.grid(True, alpha=0.3)
    savefig("fluida_bola_waktu_vs_d.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot([x["D_tube_mm"] for x in rows_D], [x["Faxen_wall_factor"] for x in rows_D], marker="o")
    plt.xlabel("Diameter dalam tabung (mm)")
    plt.ylabel("Faktor koreksi dinding Faxén")
    plt.title("Pengaruh diameter tabung terhadap efek dinding")
    plt.grid(True, alpha=0.3)
    savefig("fluida_bola_faxen_vs_D.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot([x["D_tube_mm"] for x in rows_D], [x["mu_uncorrected_Pas"] for x in rows_D], marker="o", label="Tanpa koreksi dinding")
    plt.plot([x["D_tube_mm"] for x in rows_D], [x["mu_corrected_Pas"] for x in rows_D], marker="s", label="Dengan koreksi Faxén")
    plt.axhline(BALL["mu_reference_Pas"], linestyle="--", label="Nilai acuan gliserol")
    plt.xlabel("Diameter dalam tabung (mm)")
    plt.ylabel("Viskositas dinamis hasil estimasi (Pa s)")
    plt.title("Dampak koreksi dinding pada estimasi viskositas")
    plt.legend()
    plt.grid(True, alpha=0.3)
    savefig("fluida_bola_mu_vs_D.png")

    plt.figure(figsize=(7.2, 4.4))
    plt.plot([x["d_ball_mm"] for x in rows_d], [x["Re_unbounded"] for x in rows_d], marker="o")
    plt.xlabel("Diameter bola (mm)")
    plt.ylabel("Bilangan Reynolds partikel")
    plt.title("Pemeriksaan asumsi aliran Stokes")
    plt.grid(True, alpha=0.3)
    savefig("fluida_bola_Re_vs_d.png")
    return baseline, rows_d + rows_D


def main() -> None:
    k1, k1rows = run_rotation_case_1()
    k2, k2rows = run_rotation_case_2()
    tank, tankrows = run_tank_case()
    ball, ballrows = run_ball_case()

    # Verifikasi independen K2: RK4 untuk y dan omega dibanding solusi analitik.
    Md = DISK["M_disk_kg"]
    mh = DISK["m_hang_kg"]
    I_disk = 0.5 * Md * DISK["R_disk_m"]**2
    rr = DISK["r_drum_m"]
    JJ = I_disk + mh * rr**2
    tau = DISK["tau_coulomb_Nm"]
    bb = DISK["b_viscous_Nms"]
    drive = mh * g * rr - tau
    t2 = k2["t_drop_s"]
    def rhs_disk(t, state):
        y, omega = state
        return (rr * omega, (drive - bb * omega) / JJ)
    y_rk4, omega_rk4 = rk4_pair(rhs_disk, (0.0, 0.0), 0.0, t2, 20000)
    k2_position_relerr = abs(y_rk4 - DISK["drop_m"]) / DISK["drop_m"]
    k2_omega_relerr = abs(omega_rk4 - k2["omega_end_rad_s"]) / max(abs(k2["omega_end_rad_s"]), 1e-15)

    # Verifikasi independen tangki: integrasi RK4 dh/dt dan perbandingan h(t).
    t_check = 0.70 * tank["t_empty_s"]
    At = tank["A_tank_m2"]
    ao = tank["A_orifice_m2"]
    Cd = tank["Cd"]
    def rhs_tank(t, h):
        return -Cd * ao / At * math.sqrt(2.0 * g * max(h, 0.0))
    h_rk4 = rk4_scalar(rhs_tank, TANK["h0_m"], 0.0, t_check, 20000)
    h_exact = float(tank_h(t_check, TANK["D_tank_m"], TANK["d_orifice_m"]))
    tank_h_relerr = abs(h_rk4 - h_exact) / h_exact

    checks = {
        "rotasi_k1_energy_residual_J": k1["energy_residual_J"],
        "rotasi_k1_no_slip_margin": k1["no_slip_margin"],
        "rotasi_k2_energy_residual_J": k2["energy_residual_J"],
        "rotasi_k2_RK4_position_relative_error": k2_position_relerr,
        "rotasi_k2_RK4_omega_relative_error": k2_omega_relerr,
        "tank_RK4_vs_analytic_h_relative_error": tank_h_relerr,
        "tank_analytic_time_s": tank["t_empty_s"],
        "tank_flow_initial_m3_s": tank["Q0_m3_s"],
        "ball_reference_mu_Pas": BALL["mu_reference_Pas"],
        "ball_reynolds": ball["Re_unbounded"],
        "ball_mu_corrected_error_percent": ball["error_corrected_percent"],
    }
    summary = {
        "about": "Simulasi model; bukan data eksperimen aktual.",
        "parameters": {"mears": MEARS, "disk": DISK, "tank": TANK, "falling_ball": BALL},
        "baseline_results": {"rotation_case_1_spiderwheel": k1,
                             "rotation_case_2_disk_hanging_mass": k2,
                             "fluid_case_1_tank_drain": tank,
                             "fluid_case_2_falling_ball_viscometer": ball},
        "checks": checks,
        "rotation_case_2_bias_sweep": k2rows,
        "tank_sweep": tankrows,
        "falling_ball_sweep": ballrows,
    }
    (OUT / "ringkasan_hasil.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    print("=== HASIL BASELINE ===")
    for key, obj in summary["baseline_results"].items():
        print(f"\n{key}")
        for k, v in obj.items():
            if isinstance(v, float):
                print(f"  {k}: {v:.8g}")
            else:
                print(f"  {k}: {v}")
    print("\n=== PEMERIKSAAN ===")
    for key, value in checks.items():
        print(f"{key}: {value:.8g}")
    print(f"\nGrafik: {PLOTS}")
    print(f"Tabel CSV: {TABLES}")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""Menjalankan keluaran terpisah Kode A, B, atau C.
A = dua kasus dinamika rotasi; B = tangki dikuras; C = viskometer bola jatuh.
"""
import argparse, importlib.util, json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location('simulasi', Path(__file__).with_name('simulasi_fisika_terapan.py'))
sim = importlib.util.module_from_spec(spec)
spec.loader.exec_module(sim)

p = argparse.ArgumentParser(description=__doc__)
p.add_argument('--kode', choices=['A','B','C'], required=True)
a = p.parse_args()
labels = {'A':'A_rotasi', 'B':'B_tangki_dikuras', 'C':'C_viskometer_bola_jatuh'}
out = ROOT / 'hasil' / ('kode_' + labels[a.kode])
sim.OUT = out
sim.PLOTS = out / 'grafik'
sim.TABLES = out / 'tabel'
for d in (sim.OUT, sim.PLOTS, sim.TABLES): d.mkdir(parents=True, exist_ok=True)

if a.kode == 'A':
    r1, rows1 = sim.run_rotation_case_1()
    r2, rows2 = sim.run_rotation_case_2()
    data = {'kode':'A','judul':'Dinamika rotasi: Spiderwheel Mears dan piringan-massa gantung',
            'baseline_results':{'spiderwheel':r1,'disk_hanging_mass':r2},
            'sweep':{'spiderwheel':rows1,'disk_bias':rows2}}
elif a.kode == 'B':
    r, rows = sim.run_tank_case()
    data = {'kode':'B','judul':'Mekanika fluida: tangki dikuras', 'baseline_results':r, 'sweep':rows}
else:
    r, rows = sim.run_ball_case()
    data = {'kode':'C','judul':'Mekanika fluida: viskometer bola jatuh', 'baseline_results':r, 'sweep':rows}
(out / 'hasil.json').write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding='utf-8')
print(json.dumps(data['baseline_results'], indent=2, ensure_ascii=False))
print(f"\nKeluaran Kode {a.kode} tersimpan di: {out}")

from pathlib import Path
import matplotlib.pyplot as plt
from matplotlib.patches import Circle, Rectangle, Polygon, FancyArrowPatch
import numpy as np
OUT=Path(__file__).resolve().parents[1]/'hasil'/'grafik'
OUT.mkdir(parents=True,exist_ok=True)

# Spiderwheel schematic
fig,ax=plt.subplots(figsize=(8,4.5))
ax.set_aspect('equal'); ax.axis('off')
# ramp
ax.plot([0.5,7.2],[0.5,2.4],lw=3)
ax.plot([0.5,0.5],[0.5,3.0],lw=1.5)
ax.plot([0.5,7.2],[0.5,0.5],lw=1.5)
# wheel at x 2.5, center on ramp
cx,cy=2.65,1.11
ax.add_patch(Circle((cx,cy),0.72,fill=False,lw=2))
ax.add_patch(Circle((cx,cy),0.18,fill=False,lw=2))
for ang in np.deg2rad([0,45,90,135,180,225,270,315]):
    x2=cx+0.62*np.cos(ang); y2=cy+0.62*np.sin(ang)
    ax.plot([cx,x2],[cy,y2],lw=1.2)
    ax.add_patch(Circle((x2,y2),0.07,fill=True))
# arrows and labels
ax.add_patch(FancyArrowPatch((3.65,1.42),(5.5,1.95),arrowstyle='->',mutation_scale=16,lw=1.5))
ax.text(4.25,2.05,'Arah gerak menuruni bidang',fontsize=10)
ax.annotate('Massa geser (8 buah)',xy=(3.1,1.55),xytext=(4.2,3.0),arrowprops=dict(arrowstyle='->'),fontsize=10)
ax.annotate('Hub dan poros berlapis karet',xy=(2.65,1.11),xytext=(0.7,3.05),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.text(0.65,0.72,'Δh = 0,30 m',fontsize=9)
ax.text(5.55,0.65,'Lintasan L = 1,050 m',fontsize=9)
ax.set_xlim(0,7.6); ax.set_ylim(0,3.7)
fig.tight_layout(); fig.savefig(OUT/'diagram_spiderwheel.png',dpi=200,bbox_inches='tight'); plt.close(fig)

# Disk and hanging mass
fig,ax=plt.subplots(figsize=(7.5,4.2)); ax.set_aspect('equal'); ax.axis('off')
ax.add_patch(Circle((2.0,2.1),1.0,fill=False,lw=2.5))
ax.add_patch(Circle((2.0,2.1),0.22,fill=False,lw=2))
ax.text(1.55,2.05,'Piringan',fontsize=11)
# drum/tangent string
ax.add_patch(Circle((2.0,2.1),0.32,fill=False,lw=1.6))
ax.plot([2.31,4.2],[2.35,2.35],lw=1.6)
ax.plot([4.2,4.2],[2.35,0.8],lw=1.6)
ax.add_patch(Rectangle((3.85,0.35),0.7,0.45,fill=False,lw=2))
ax.text(3.93,0.49,'m',fontsize=11)
ax.add_patch(FancyArrowPatch((4.9,1.75),(4.9,0.9),arrowstyle='->',mutation_scale=15,lw=1.5))
ax.text(5.0,1.35,'Gerak turun',fontsize=9)
ax.add_patch(FancyArrowPatch((1.2,3.25),(2.3,3.25),connectionstyle='arc3,rad=-0.5',arrowstyle='->',mutation_scale=14,lw=1.5))
ax.text(0.8,3.55,'ω',fontsize=12)
ax.annotate('Drum r = 0,020 m',xy=(2.26,2.32),xytext=(3.1,3.3),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.annotate('Torsi gesek τf dan bω',xy=(2.0,2.1),xytext=(0.0,0.5),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.set_xlim(-0.2,5.8); ax.set_ylim(0,4)
fig.tight_layout(); fig.savefig(OUT/'diagram_piringan_katrol.png',dpi=200,bbox_inches='tight'); plt.close(fig)

# Tank draining
fig,ax=plt.subplots(figsize=(5.2,5.1)); ax.axis('off')
ax.add_patch(Rectangle((1.3,1.0),2.0,3.2,fill=False,lw=2.2))
ax.add_patch(Rectangle((1.32,1.02),1.96,2.45,fill=True,alpha=0.18))
ax.plot([1.3,3.3],[3.45,3.45],linestyle='--',lw=1.2)
ax.add_patch(Rectangle((3.28,1.05),0.8,0.18,fill=False,lw=1.5))
ax.add_patch(FancyArrowPatch((4.1,1.1),(4.9,1.1),arrowstyle='->',mutation_scale=16,lw=1.6))
ax.text(4.25,1.32,'Q(t)',fontsize=11)
ax.annotate('h(t)',xy=(1.0,2.2),xytext=(0.35,2.4),arrowprops=dict(arrowstyle='<->'),fontsize=11)
ax.annotate('Muka air',xy=(2.4,3.45),xytext=(3.6,3.7),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.text(1.6,0.5,'Outlet tajam: d = 50 mm',fontsize=9)
ax.text(1.6,4.35,'Tangki silinder: D = 1,0 m',fontsize=10)
ax.text(1.6,3.1,'Air',fontsize=10)
ax.set_xlim(0,5.2); ax.set_ylim(0,5)
fig.tight_layout(); fig.savefig(OUT/'diagram_tangki_dikuras.png',dpi=200,bbox_inches='tight'); plt.close(fig)

# Falling ball viscometer
fig,ax=plt.subplots(figsize=(5.0,5.0)); ax.set_aspect('equal'); ax.axis('off')
ax.add_patch(Rectangle((1.25,0.6),2.0,3.9,fill=False,lw=2.2))
ax.add_patch(Rectangle((1.28,0.64),1.94,3.82,fill=True,alpha=0.15))
ax.add_patch(Circle((2.25,2.55),0.18,fill=False,lw=2))
ax.add_patch(FancyArrowPatch((2.25,3.0),(2.25,2.0),arrowstyle='->',mutation_scale=15,lw=1.5))
ax.plot([1.25,3.25],[1.25,1.25],linestyle='--',lw=1.2)
ax.plot([1.25,3.25],[3.85,3.85],linestyle='--',lw=1.2)
ax.annotate('Jarak ukur L = 0,20 m',xy=(3.3,2.55),xytext=(3.7,2.5),arrowprops=dict(arrowstyle='<->'),fontsize=9)
ax.annotate('Bola baja, d = 2 mm',xy=(2.25,2.55),xytext=(0.0,3.3),arrowprops=dict(arrowstyle='->'),fontsize=9)
ax.text(1.5,1.65,'Gliserol',fontsize=10)
ax.text(1.0,4.75,'Tabung transparan D = 50 mm',fontsize=10)
ax.set_xlim(0,5.6); ax.set_ylim(0,5.2)
fig.tight_layout(); fig.savefig(OUT/'diagram_viskometer_bola.png',dpi=200,bbox_inches='tight'); plt.close(fig)
