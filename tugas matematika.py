from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

def create_exam_answer_sheet():
    doc = Document()

    # Style configuration
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(12)

    # Title
    title = doc.add_heading('JAWABAN UJIAN MATEMATIKA DISKRIT', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # --- SOAL 1 ---
    doc.add_heading('Nomor 1: Himpunan', level=1)
    
    doc.add_paragraph("Diketahui:")
    p = doc.add_paragraph()
    p.add_run("Semesta (S) = {win97, win98, win98SE, winME, win2000, winXP, win7, win8, win10, win11}\n")
    p.add_run("A = {win97, win98, win98SE, winME}\n")
    p.add_run("B = {winME, win2000, winXP, win7}\n")
    p.add_run("C = {win7, win8, win10, win11}")

    doc.add_paragraph("Jawaban:")
    
    # 1a
    doc.add_paragraph("a. (A ∪ B) - B", style='List Number')
    doc.add_paragraph("   = {win97, win98, win98SE, winME, win2000, winXP, win7} - {winME, win2000, winXP, win7}")
    doc.add_paragraph("   = {win97, win98, win98SE}")

    # 1b
    doc.add_paragraph("b. (A ∩ B) ∪ C’", style='List Number')
    doc.add_paragraph("   = {winME} ∪ {win97, win98, win98SE, winME, win2000, winXP}")
    doc.add_paragraph("   = {win97, win98, win98SE, winME, win2000, winXP}")

    # 1c
    doc.add_paragraph("c. (A ⊕ B) - C", style='List Number')
    doc.add_paragraph("   = {win97, win98, win98SE, win2000, winXP, win7} - {win7, win8, win10, win11}")
    doc.add_paragraph("   = {win97, win98, win98SE, win2000, winXP}")

    # 1d
    doc.add_paragraph("d. (B - C) ⊕ A", style='List Number')
    doc.add_paragraph("   = {winME, win2000, winXP} ⊕ {win97, win98, win98SE, winME}")
    doc.add_paragraph("   = {win97, win98, win98SE, win2000, winXP}")

    # 1e
    doc.add_paragraph("e. (A ∩ B) ∪ (A ∩ C)’", style='List Number')
    doc.add_paragraph("   = {winME} ∪ (Himpunan Kosong)’")
    doc.add_paragraph("   = {winME} ∪ Semesta")
    doc.add_paragraph("   = Semesta (S) / {win97, win98, win98SE, winME, win2000, winXP, win7, win8, win10, win11}")

    # 1f
    doc.add_paragraph("f. (A - B) ∩ C’", style='List Number')
    doc.add_paragraph("   = {win97, win98, win98SE} ∩ {win97, win98, win98SE, winME, win2000, winXP}")
    doc.add_paragraph("   = {win97, win98, win98SE}")

    # --- SOAL 2 ---
    doc.add_heading('Nomor 2: Fungsi', level=1)
    doc.add_paragraph("Diketahui: A = {1, 2, 3}, B = {u, v, w, x}, f = {(1, w), (2, u), (3, v)}")
    
    doc.add_paragraph("Analisis:", style='List Bullet')
    p = doc.add_paragraph()
    p.add_run("• Merupakan Fungsi: YA.\n").bold = True
    p.add_run("  Alasan: Setiap anggota domain A (1, 2, 3) memiliki tepat satu pasangan di B.")
    
    p = doc.add_paragraph()
    p.add_run("• Fungsi Satu-ke-Satu (Injektif): YA.\n").bold = True
    p.add_run("  Alasan: Setiap anggota A dipasangkan ke anggota B yang berbeda (w ≠ u ≠ v).")

    p = doc.add_paragraph()
    p.add_run("• Fungsi Pada (Surjektif): BUKAN.\n").bold = True
    p.add_run("  Alasan: Ada anggota kodomain B yaitu 'x' yang tidak memiliki pasangan di A (Range ≠ Kodomain).")

    # --- SOAL 3 ---
    doc.add_heading('Nomor 3: Induksi Matematika', level=1)
    doc.add_paragraph("Soal: Buktikan 1·2 + 2·3 + ... + n(n+1) = n(n+1)(n+2)/3")

    doc.add_paragraph("Langkah 1: Basis Induksi (n=1)", style='List Bullet')
    doc.add_paragraph("Ruas Kiri: 1(1+1) = 2")
    doc.add_paragraph("Ruas Kanan: 1(1+1)(1+2) / 3 = (1·2·3)/3 = 2")
    doc.add_paragraph("Kiri = Kanan (Terbukti Benar).")

    doc.add_paragraph("Langkah 2: Hipotesis Induksi (n=k)", style='List Bullet')
    doc.add_paragraph("Asumsikan benar untuk n=k:")
    doc.add_paragraph("1·2 + 2·3 + ... + k(k+1) = [k(k+1)(k+2)] / 3")

    doc.add_paragraph("Langkah 3: Langkah Induksi (n=k+1)", style='List Bullet')
    doc.add_paragraph("Akan dibuktikan benar untuk n = k+1.")
    doc.add_paragraph("Tambahkan suku ke-(k+1) pada kedua ruas:")
    doc.add_paragraph("= [k(k+1)(k+2)] / 3  +  (k+1)(k+2)")
    doc.add_paragraph("= [k(k+1)(k+2) + 3(k+1)(k+2)] / 3   (Samakan penyebut)")
    doc.add_paragraph("= [(k+1)(k+2) · (k + 3)] / 3        (Faktorkan (k+1)(k+2) keluar)")
    doc.add_paragraph("= [(k+1)((k+1)+1)((k+1)+2)] / 3")
    doc.add_paragraph("(Terbukti Benar sesuai bentuk rumus awal).")

    # --- SOAL 4 ---
    doc.add_heading('Nomor 4: Logika Proposisi', level=1)
    doc.add_paragraph("Diketahui:")
    doc.add_paragraph("p = Saya mahasiswa Informatika (Benar / T)")
    doc.add_paragraph("q = Saya tidak mengambil Matdis (Salah / F)")

    doc.add_paragraph("Jawaban:", style='List Bullet')
    doc.add_paragraph("a. ~p (Negasi Benar) = SALAH (False)")
    doc.add_paragraph("b. p ∨ q (Benar ATAU Salah) = BENAR (True)")
    doc.add_paragraph("c. p ∧ q (Benar DAN Salah) = SALAH (False)")
    doc.add_paragraph("d. p → q (Jika Benar maka Salah) = SALAH (False)")
    doc.add_paragraph("e. p ↔ q (Benar jika hanya jika Salah) = SALAH (False)")

    # --- SOAL 5 ---
    doc.add_heading('Nomor 5: Rangkaian Logika', level=1)
    doc.add_paragraph("Fungsi Boolean: f(x,y) = x’y + xy’ + y’")
    doc.add_paragraph("Komponen yang digambar:", style='List Bullet')
    
    doc.add_paragraph("1. Gerbang NOT (Inverter):", style='List Bullet 2')
    doc.add_paragraph("   - Input x → Output x’")
    doc.add_paragraph("   - Input y → Output y’")

    doc.add_paragraph("2. Gerbang AND (Kali):", style='List Bullet 2')
    doc.add_paragraph("   - Gerbang AND 1: Masukan (x’) dan (y) → Hasil (x’y)")
    doc.add_paragraph("   - Gerbang AND 2: Masukan (x) dan (y’) → Hasil (xy’)")

    doc.add_paragraph("3. Gerbang OR (Tambah):", style='List Bullet 2')
    doc.add_paragraph("   - Masukan diambil dari: Hasil AND 1, Hasil AND 2, dan garis y’")
    doc.add_paragraph("   - Output Akhir = x’y + xy’ + y’")

    # --- SOAL 6 ---
    doc.add_heading('Nomor 6: Deret Fibonacci', level=1)
    
    doc.add_paragraph("Definisi:", style='List Bullet')
    doc.add_paragraph("Deret angka dimana setiap angka adalah hasil penjumlahan dari dua angka sebelumnya.")
    
    doc.add_paragraph("Rumus:", style='List Bullet')
    doc.add_paragraph("Fn = Fn-1 + Fn-2")
    doc.add_paragraph("(Syarat awal: F0 = 0, F1 = 1)")
    
    doc.add_paragraph("Contoh Barisan:", style='List Bullet')
    doc.add_paragraph("0, 1, 1, 2, 3, 5, 8, 13, 21, ...")
    doc.add_paragraph("(Contoh: 1+1=2, 1+2=3, 2+3=5)")

    # Save document in current working directory
    file_name = "Jawaban_Ujian_Matematika_Diskrit.docx"
    file_path = os.path.join(os.getcwd(), file_name)
    doc.save(file_path)
    return file_path


if __name__ == "__main__":
    path = create_exam_answer_sheet()
    print("Saved:", path)