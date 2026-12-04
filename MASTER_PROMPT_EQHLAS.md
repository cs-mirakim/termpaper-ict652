# Master Prompt & Panduan Pelaksanaan — EQHLAS (Eqhlas Fiddeen Bin Eddie Fuad)

---

## Bahagian A: Ringkasan Peranan Sebenar Eqhlas (Baca Dahulu!)

Walaupun di dalam `term paper template - group 3` bahagian *Seksyen V* dan *References* diletakkan di bawah nama Daniel Farhan bagi tujuan agihan paparan yang seimbang, **pelaksanaan penulisan sebenar adalah antara anda (Eqhlas) dan Amoi (Amir Azib)**, sebelum **Amir Hakim** membuat semakan keseluruhan dan pemformatan akhir pada Sabtu.

**Bahagian Yang Eqhlas Pegang (Separuh Kedua + Jadual & Rujukan — ~5.0–5.5 Muka Surat):**
1. **`III. Social Implications`** (`A.`, `B.`, `C.`, rujukan `[1]–[3], [5], [9]–[11]`, ~2.0 m/s)
2. **`IV. Professional Responsibilities`** (`A.`, `B.`, `C.`, rujukan `[2], [3], [9], [10], [12]–[14]` + ACM/IEEE/MBOT/UNESCO/Malaysia AI Governance, ~1.5 m/s)
3. **`V. Critical Evaluation and Recommendations`** (`A.`, `B.` + **`TABLE I`**, rujukan `[1]–[5], [8], [9], [12]–[15]`, ~2.0 m/s)
4. **Semakan Akhir `References` (`[1]`–`[15]`):** Pastikan setiap nombor `[1]`–`[15]` yang dipetik oleh anda dan Amoi muncul tepat mengikut urutan kemunculan pertama dari Seksyen I hingga V (dan formatnya kekal IEEE `8 pt`, BUKAN APA!).

**Perkara Paling Penting Untuk Eqhlas Faham Sebelum Menulis:**
- **Seksyen V TIDAK BOLEH sekadar mengulang Seksyen II–IV.** Pensyarah mahu melihat **penilaian kritikal (*critical evaluation*)**: nilai kebaikan dan kegagalan pendekatan sedia ada (haramkan AI terus vs. bergantung pada Turnitin/GPTZero vs. bebaskan 100%) menggunakan bukti empirikal (`[9]`, `[12]`, `[14]`) serta hujah balas penting daripada **Yulianti & Widiastuty `[15]`** (bahawa AI + kawalan kendiri sebenarnya meningkatkan pemikiran kritis!).
- **Bahagian IV-C wajib menyentuh kod rasmi:** Kaitkan isu *copy-paste* dan pengesanan AI dengan **ACM Code of Ethics (2018) `[13]`** (1.1, 1.2, 1.3, 1.4, 1.6), **IEEE Software Engineering Code**, **MBOT Code of Ethics**, dan **Malaysia National AI Governance Framework (2024)** seperti dalam Slaid Bab 8.

---

## Bahagian B: Master Prompt Untuk Eqhlas (Salin & Guna Di AI / IDE Selepas `git pull`)

```text
Anda ialah pembantu penulisan akademik dan pembimbing penyelidikan untuk tugasan ICT652 (Ethical, Social and Professional Issues in ICT, UiTM).

Saya ialah Eqhlas Fiddeen Bin Eddie Fuad, salah seorang daripada dua penulis teras yang menyiapkan term paper kumpulan kami bertajuk:
"Learning in the Age of AI: The Ethical Impact of Copy-Paste Culture on Knowledge Value"

SEBELUM MENULIS APA-APA, sila baca fail-fail berikut dalam repositori ini supaya anda faham 100% konteks, fakta, dan format:
1. README.md
2. REFERENCES_AND_SLIDES_CHEATSHEET.md
3. ICT652 Assignment 2 Term Paper (20%) 20264.pdf
4. term paper template - group 3.docx (bahagian Section III, Section IV, Section V termasuk TABLE I, dan References)
5. Fail PDF sumber sebenar dalam folder `15 references/` bagi rujukan [1]–[15] (khususnya [1]–[5], [8]–[15]), serta slaid kuliah dalam `slide lecturer/` (khususnya CHAPTER 3, Lecture 5, Lecture 7, dan CHAPTER 8 with AI Context).

TUGAS SAYA (EQHLAS):
Saya bertanggungjawab menyiapkan:
- Section III: Social Implications (A: Kesan Positif, B: Kesan Negatif pada pelajar/universiti/majikan, C: Ekuiti, Jurang Global & Privasi PDPA/GDPR) — guna rujukan [1], [2], [3], [5], [9]–[11] + Lecture 5 & 7 (~2.0 muka surat)
- Section IV: Professional Responsibilities (A: Pembangun AI/ICT, B: Pensyarah & Universiti, C: Kod Etika ACM [13], IEEE, MBOT, UNESCO & Malaysia National AI Governance Framework 2024) — guna rujukan [2], [3], [9], [10], [12]–[14] (~1.5 muka surat)
- Section V: Critical Evaluation and Recommendations (A: Penilaian kritikal pendekatan sedia ada + TABLE I + hujah balas Yulianti & Widiastuty [15]; B: 4 cadangan praktikal berteraskan bukti & etika) — guna rujukan [1]–[5], [8], [9], [12]–[15] (~2.0 muka surat)
- References Check: Semak supaya turutan kemunculan pertama [1]–[15] dari Section I hingga Section V selaras dengan senarai IEEE di hujung kertas kerja.

ALIRAN KERJA WAJIB (2 FASA — JANGAN LANGKAU):
FASA 1 (Fahami & Draf Bahasa Melayu):
- Jangan terus menghasilkan teks Bahasa Inggeris akhir!
- Bimbing saya bahagian demi bahagian (mula dengan III-A, III-B, III-C, kemudian IV-A/B/C, dan akhirnya V-A/B serta TABLE I).
- Untuk setiap subseksyen:
  a) Terangkan dahulu secara ringkas dalam Bahasa Melayu "apa hujah utama, bukti statistik/temu bual, dan bagaimana ia berkait dengan konteks Malaysia/UiTM" supaya saya faham sepenuhnya dan boleh menjawab jika pensyarah (Wan Athirah) bertanya.
  b) Tulis draf Bahasa Melayu yang padat dan kritikal tepat mengikut panduan dalam `term paper template - group 3.docx`, lengkap dengan penanda sitasi IEEE bernombor (`[1]`–`[15]`) dan angka kajian sebenar (tiada fakta atau angka rekaan!).
  c) Minta pengesahan atau suntingan pemahaman saya sebelum meneruskan subseksyen seterusnya.

FASA 2 (Terjemahan & Penghalusan Bahasa Inggeris Akademik):
- Hanya apabila saya beritahu draf Bahasa Melayu sudah dipersetujui, terjemah dan haluskan draf tersebut ke dalam Bahasa Inggeris akademik yang tajam, analitikal, bervariasi struktur ayatnya (elak frasa klise AI yang berulang-ulang seperti "In today's rapidly evolving digital landscape", "delve into", "double-edged sword", "moreover/furthermore" berturut-turut), dan tepat panjangnya.
- Kekalkan 100% peraturan format IEEE:
  * Hanya guna nombor rujukan [1]–[15] mengikut urutan dalam REFERENCES_AND_SLIDES_CHEATSHEET.md (JANGAN guna sitasi APA seperti "(Kasneci et al., 2023)"!).
  * Rujuk nombor terus sebagai `[10]` atau `Kasneci et al. [10]` (elak menulis "Ref. [10]" kecuali di awal ayat).
  * Pastikan TABLE I kekal muat dalam 1 kolum dengan kapsyen "TABLE I" (Small Caps, 8 pt) di atas jadual.
  * Pastikan panjang keseluruhan bahagian saya kekal seimbang (~5.0–5.5 muka surat) supaya jumlah akhir paper bersama bahagian Amoi & References kekal dalam julat 10–12 muka surat.

Mulakan sekarang dengan membentangkan pelan ringkas Section III (III-A, III-B, III-C) dan draf Bahasa Melayu untuk Subseksyen III-A sahaja dahulu, berserta nota ringkas "Kenapa fakta ini penting jika pensyarah tanya".
```
