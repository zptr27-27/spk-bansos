"""
SPK Penerima Bantuan Sosial - metode SAW
Aplikasi desktop (Tkinter) berorientasi objek, tampilan bergaya form VB.NET.

Cara menjalankan (Tkinter sudah bawaan Python, tidak perlu install apa pun):
    python app_desktop.py

Kelas: Kriteria (+ KriteriaKategori, KriteriaRentang), Warga, Database, Hasil, MetodeSAW,
       FormUtama, TabWarga, TabKriteria, TabHasil, FormDetail
"""
import csv
import sqlite3
import tkinter as tk
from contextlib import contextmanager
from dataclasses import dataclass, field, fields
from tkinter import filedialog, messagebox, ttk
from typing import Optional


# ============================================================================
# 1. KRITERIA  (nilai 1-5, makin besar = makin layak dibantu; semua bertipe benefit)
# ============================================================================
class Kriteria:
    """Kelas induk. Setiap kriteria mengubah data warga menjadi nilai 1-5."""

    def __init__(self, kode, nama, bobot_awal):
        self.kode = kode
        self.nama = nama
        self.bobot_awal = bobot_awal

    def nilai(self, warga):
        raise NotImplementedError

    def keterangan(self):
        raise NotImplementedError


class KriteriaKategori(Kriteria):
    """Kriteria berupa pilihan teks. pilihan = {teks: nilai}."""

    def __init__(self, kode, nama, bobot_awal, pilihan):
        super().__init__(kode, nama, bobot_awal)
        self.pilihan = pilihan

    def nilai(self, warga):
        return self.pilihan.get(getattr(warga, self.kode), 1)

    def keterangan(self):
        return ", ".join(f"{teks} = {n}" for teks, n in self.pilihan.items())


class KriteriaRentang(Kriteria):
    """Kriteria berupa angka. aturan = [(fungsi_cek, nilai, label)], dicek dari atas ke bawah."""

    def __init__(self, kode, nama, bobot_awal, aturan):
        super().__init__(kode, nama, bobot_awal)
        self.aturan = aturan

    def nilai(self, warga):
        v = getattr(warga, self.kode)
        return next((n for cek, n, _ in self.aturan if cek(v)), 1)

    def keterangan(self):
        return ", ".join(f"{label} = {n}" for _, n, label in self.aturan)


# Ubah bobot awal dan skala nilai di sini sesuai ketentuan program bantuan Anda.
DAFTAR_KRITERIA = [
    KriteriaRentang("umur", "Umur", 0.08, [
        (lambda v: v >= 60, 5, "60 tahun ke atas"), (lambda v: v >= 50, 4, "50-59"),
        (lambda v: v >= 40, 3, "40-49"), (lambda v: v >= 25, 2, "25-39"),
        (lambda v: True, 1, "di bawah 25")]),
    KriteriaKategori("pekerjaan", "Pekerjaan", 0.10, {
        "Tidak Bekerja": 5, "Buruh Harian/Serabutan": 4, "Petani/Nelayan": 3,
        "Wiraswasta/Pedagang Kecil": 2, "Karyawan Swasta": 2, "PNS/TNI/Polri/BUMN": 1}),
    KriteriaRentang("pendapatan", "Pendapatan per bulan", 0.20, [
        (lambda v: v <= 1_000_000, 5, "sampai Rp1 jt"), (lambda v: v <= 2_000_000, 4, "sampai Rp2 jt"),
        (lambda v: v <= 3_000_000, 3, "sampai Rp3 jt"), (lambda v: v <= 4_000_000, 2, "sampai Rp4 jt"),
        (lambda v: True, 1, "di atas Rp4 jt")]),
    KriteriaKategori("status", "Status perkawinan", 0.07, {
        "Cerai Mati": 5, "Cerai Hidup": 4, "Kawin": 3, "Belum Kawin": 2}),
    KriteriaKategori("rumah", "Kondisi rumah", 0.15, {
        "Tidak Punya/Menumpang": 5, "Tidak Layak (lantai tanah, dinding bambu)": 4,
        "Semi Permanen": 3, "Permanen Sederhana": 2, "Permanen Baik": 1}),
    KriteriaKategori("pendidikan", "Pendidikan", 0.08, {
        "Tidak Sekolah": 5, "SD": 4, "SMP": 3, "SMA/SMK": 2, "Diploma/Sarjana": 1}),
    KriteriaKategori("disabilitas", "Disabilitas", 0.10, {
        "Tidak Ada": 1, "Ringan": 3, "Sedang": 4, "Berat": 5}),
    KriteriaRentang("aset", "Aset", 0.10, [
        (lambda v: v <= 5_000_000, 5, "sampai Rp5 jt"), (lambda v: v <= 20_000_000, 4, "sampai Rp20 jt"),
        (lambda v: v <= 50_000_000, 3, "sampai Rp50 jt"), (lambda v: v <= 100_000_000, 2, "sampai Rp100 jt"),
        (lambda v: True, 1, "di atas Rp100 jt")]),
    KriteriaRentang("tanggungan", "Jumlah tanggungan", 0.12, [
        (lambda v: v >= 6, 5, "6 orang atau lebih"), (lambda v: v == 5, 4, "5 orang"),
        (lambda v: v == 4, 3, "4 orang"), (lambda v: v >= 2, 2, "2-3 orang"),
        (lambda v: True, 1, "0-1 orang")]),
]


# ============================================================================
# 2. OBJEK DATA
# ============================================================================
@dataclass
class Warga:
    """Satu calon penerima bantuan."""
    nik: str
    nama: str
    umur: int
    pekerjaan: str
    pendapatan: int
    status: str
    rumah: str
    pendidikan: str
    disabilitas: str
    aset: int
    tanggungan: int
    id: Optional[int] = None

    @classmethod
    def dari_form(cls, f):
        return cls(nik=f["nik"].strip(), nama=f["nama"].strip(), umur=int(f["umur"]),
                   pekerjaan=f["pekerjaan"], pendapatan=int(f["pendapatan"]), status=f["status"],
                   rumah=f["rumah"], pendidikan=f["pendidikan"], disabilitas=f["disabilitas"],
                   aset=int(f["aset"]), tanggungan=int(f["tanggungan"]))

    def nilai_kriteria(self, daftar_kriteria):
        """Baris matriks keputusan (X) milik warga ini."""
        return {k.kode: k.nilai(self) for k in daftar_kriteria}


KOLOM_WARGA = [f.name for f in fields(Warga) if f.name != "id"]

CONTOH_WARGA = [Warga(*t) for t in [
    ("1271010101620001", "Siti Aminah", 62, "Tidak Bekerja", 300000, "Cerai Mati", "Tidak Layak (lantai tanah, dinding bambu)", "Tidak Sekolah", "Ringan", 1000000, 3),
    ("1271010101790002", "Budi Santoso", 45, "Buruh Harian/Serabutan", 1200000, "Kawin", "Semi Permanen", "SD", "Tidak Ada", 3000000, 5),
    ("1271010101860003", "Rina Marlina", 38, "Wiraswasta/Pedagang Kecil", 2500000, "Cerai Hidup", "Permanen Sederhana", "SMP", "Tidak Ada", 15000000, 3),
    ("1271010101720004", "Agus Pratama", 52, "Petani/Nelayan", 900000, "Kawin", "Tidak Layak (lantai tanah, dinding bambu)", "SD", "Sedang", 4000000, 6),
    ("1271010101950005", "Dewi Lestari", 29, "Karyawan Swasta", 3800000, "Kawin", "Permanen Baik", "SMA/SMK", "Tidak Ada", 60000000, 2),
    ("1271010101660006", "Hendra Gunawan", 58, "Tidak Bekerja", 0, "Kawin", "Tidak Punya/Menumpang", "SMP", "Berat", 0, 4),
    ("1271010101830007", "Lina Marpaung", 41, "Buruh Harian/Serabutan", 1500000, "Cerai Mati", "Semi Permanen", "SMP", "Tidak Ada", 8000000, 4),
    ("1271010101890008", "Rizal Nasution", 35, "PNS/TNI/Polri/BUMN", 6000000, "Kawin", "Permanen Baik", "Diploma/Sarjana", "Tidak Ada", 250000000, 2),
]]


# ============================================================================
# 3. DATABASE
# ============================================================================
class Database:
    """Pembungkus SQLite: semua perintah SQL ada di kelas ini."""

    def __init__(self, path, daftar_kriteria):
        self.path = path
        with self._koneksi() as con:
            con.executescript("""
                CREATE TABLE IF NOT EXISTS warga(
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    nik TEXT UNIQUE NOT NULL, nama TEXT NOT NULL, umur INTEGER, pekerjaan TEXT,
                    pendapatan INTEGER, status TEXT, rumah TEXT, pendidikan TEXT,
                    disabilitas TEXT, aset INTEGER, tanggungan INTEGER);
                CREATE TABLE IF NOT EXISTS bobot(kode TEXT PRIMARY KEY, bobot REAL NOT NULL);
            """)
            for k in daftar_kriteria:
                con.execute("INSERT OR IGNORE INTO bobot VALUES(?,?)", (k.kode, k.bobot_awal))

    @contextmanager
    def _koneksi(self):
        con = sqlite3.connect(self.path)
        con.row_factory = sqlite3.Row
        try:
            yield con
            con.commit()
        finally:
            con.close()

    def semua_warga(self, q=""):
        with self._koneksi() as con:
            rows = con.execute("SELECT * FROM warga WHERE nama LIKE ? OR nik LIKE ? ORDER BY id",
                               (f"%{q}%", f"%{q}%")).fetchall()
        return [Warga(**dict(r)) for r in rows]

    def cari(self, id):
        with self._koneksi() as con:
            row = con.execute("SELECT * FROM warga WHERE id=?", (id,)).fetchone()
        return Warga(**dict(row)) if row else None

    def simpan(self, warga):
        nilai = [getattr(warga, c) for c in KOLOM_WARGA]
        with self._koneksi() as con:
            if warga.id:
                con.execute("UPDATE warga SET " + ",".join(f"{c}=?" for c in KOLOM_WARGA) + " WHERE id=?",
                            nilai + [warga.id])
            else:
                con.execute(f"INSERT INTO warga({','.join(KOLOM_WARGA)}) "
                            f"VALUES({','.join('?' * len(KOLOM_WARGA))})", nilai)

    def hapus(self, id):
        with self._koneksi() as con:
            con.execute("DELETE FROM warga WHERE id=?", (id,))

    def tambah_contoh(self, daftar):
        with self._koneksi() as con:
            for w in daftar:
                con.execute(f"INSERT OR IGNORE INTO warga({','.join(KOLOM_WARGA)}) "
                            f"VALUES({','.join('?' * len(KOLOM_WARGA))})",
                            [getattr(w, c) for c in KOLOM_WARGA])

    def ambil_bobot(self):
        with self._koneksi() as con:
            return {r["kode"]: r["bobot"] for r in con.execute("SELECT * FROM bobot")}

    def simpan_bobot(self, bobot):
        with self._koneksi() as con:
            for kode, b in bobot.items():
                con.execute("UPDATE bobot SET bobot=? WHERE kode=?", (b, kode))


# ============================================================================
# 4. METODE SAW
#    r_ij = x_ij / max(x_j)        V_i = jumlah( w_j * r_ij )
# ============================================================================
@dataclass
class Hasil:
    """Hasil perhitungan satu warga."""
    warga: Warga
    x: dict                                   # nilai kriteria (matriks keputusan)
    r: dict = field(default_factory=dict)     # nilai normalisasi
    v: float = 0.0                            # nilai preferensi
    rank: int = 0

    def keputusan(self, kuota):
        return "Layak" if self.rank <= kuota else "Tidak Layak"


class MetodeSAW:
    def __init__(self, daftar_kriteria, bobot):
        total = sum(bobot.values()) or 1  # bobot otomatis dinormalisasi agar total = 1
        self.kriteria = daftar_kriteria
        self.bobot = {k.kode: bobot.get(k.kode, 0) / total for k in daftar_kriteria}

    def hitung(self, daftar_warga):
        hasil = [Hasil(w, w.nilai_kriteria(self.kriteria)) for w in daftar_warga]
        if not hasil:
            return []
        maks = {k.kode: max(h.x[k.kode] for h in hasil) or 1 for k in self.kriteria}
        for h in hasil:
            h.r = {kode: h.x[kode] / maks[kode] for kode in maks}
            h.v = sum(self.bobot[kode] * h.r[kode] for kode in maks)
        hasil.sort(key=lambda h: h.v, reverse=True)
        for i, h in enumerate(hasil, 1):
            h.rank = i
        return hasil


# ============================================================================
# 5. TAMPILAN DESKTOP (Tkinter) - padanannya di VB.NET:
#    Tk / Toplevel = Form          ttk.Notebook  = TabControl
#    ttk.LabelFrame = GroupBox     ttk.Entry     = TextBox
#    ttk.Combobox   = ComboBox     ttk.Treeview  = DataGridView
#    messagebox     = MessageBox   def btn_xxx_click = event Button_Click
# ============================================================================
FIELD_FORM = [  # (kolom, label, jenis)
    ("nik", "NIK", "teks"), ("nama", "Nama lengkap", "teks"), ("umur", "Umur (tahun)", "teks"),
    ("pekerjaan", "Pekerjaan", "pilihan"), ("pendapatan", "Pendapatan per bulan (Rp)", "teks"),
    ("status", "Status perkawinan", "pilihan"), ("rumah", "Kondisi rumah", "pilihan"),
    ("pendidikan", "Pendidikan", "pilihan"), ("disabilitas", "Disabilitas", "pilihan"),
    ("aset", "Estimasi nilai aset (Rp)", "teks"), ("tanggungan", "Jumlah tanggungan", "teks"),
]


def rp(n):
    return "Rp " + f"{n:,.0f}".replace(",", ".")


def buat_grid(parent, kolom, tinggi=14):
    """Membuat 'DataGridView'. kolom = [(id, judul, lebar, rata)]. Mengembalikan (bingkai, grid)."""
    bingkai = ttk.Frame(parent)
    grid = ttk.Treeview(bingkai, columns=[c[0] for c in kolom], show="headings",
                        height=tinggi, selectmode="browse")
    for kid, judul, lebar, rata in kolom:
        grid.heading(kid, text=judul)
        grid.column(kid, width=lebar, anchor=rata)
    sb_v = ttk.Scrollbar(bingkai, orient="vertical", command=grid.yview)
    sb_h = ttk.Scrollbar(bingkai, orient="horizontal", command=grid.xview)
    grid.configure(yscrollcommand=sb_v.set, xscrollcommand=sb_h.set)
    grid.grid(row=0, column=0, sticky="nsew")
    sb_v.grid(row=0, column=1, sticky="ns")
    sb_h.grid(row=1, column=0, sticky="ew")
    bingkai.rowconfigure(0, weight=1)
    bingkai.columnconfigure(0, weight=1)
    grid.tag_configure("selang", background=WARNA["selang"], foreground=WARNA["teks"])
    grid.tag_configure("layak", background=WARNA["sorot"], foreground=WARNA["teks"])
    return bingkai, grid


def isi_grid(grid, baris, tag=None):
    """baris = [(iid, nilai_kolom)]. tag = fungsi (indeks, nilai) -> nama tag."""
    grid.delete(*grid.get_children())
    for i, (iid, nilai) in enumerate(baris):
        t = tag(i, nilai) if tag else ("selang" if i % 2 else "")
        grid.insert("", "end", iid=iid, values=nilai, tags=(t,) if t else ())


class TabWarga(ttk.Frame):
    """Tab 'Data Warga': input data (kiri) dan tabel data (kanan)."""

    def __init__(self, master, app):
        super().__init__(master, padding=8)
        self.app = app
        self.id_terpilih = None
        self.var = {}

        grup = ttk.LabelFrame(self, text="Input data warga", padding=10)
        grup.pack(side="left", fill="y")
        for i, (kode, label, jenis) in enumerate(FIELD_FORM):
            ttk.Label(grup, text=label).grid(row=i, column=0, sticky="w", pady=3, padx=(0, 10))
            self.var[kode] = tk.StringVar()
            if jenis == "pilihan":
                kontrol = ttk.Combobox(grup, textvariable=self.var[kode], width=38,
                                       values=list(app.opsi[kode]), state="readonly")
            else:
                kontrol = ttk.Entry(grup, textvariable=self.var[kode], width=40)
            kontrol.grid(row=i, column=1, pady=3)

        tombol = ttk.Frame(grup)
        tombol.grid(row=len(FIELD_FORM), column=0, columnspan=2, pady=(12, 0), sticky="ew")
        for teks, aksi in [("Tambah", self.btn_tambah_click), ("Ubah", self.btn_ubah_click),
                           ("Hapus", self.btn_hapus_click), ("Bersihkan", self.btn_bersihkan_click)]:
            ttk.Button(tombol, text=teks, command=aksi).pack(side="left", expand=True, fill="x", padx=2)

        kanan = ttk.Frame(self)
        kanan.pack(side="left", fill="both", expand=True, padx=(10, 0))
        cari = ttk.Frame(kanan)
        cari.pack(fill="x", pady=(0, 6))
        ttk.Label(cari, text="Cari nama / NIK:").pack(side="left")
        self.var_cari = tk.StringVar()
        entri = ttk.Entry(cari, textvariable=self.var_cari, width=28)
        entri.pack(side="left", padx=6)
        entri.bind("<Return>", lambda e: self.muat())
        ttk.Button(cari, text="Cari", command=self.muat).pack(side="left")
        self.lbl_jumlah = ttk.Label(cari, text="")
        self.lbl_jumlah.pack(side="right")

        bingkai, self.grid_data = buat_grid(kanan, [
            ("nik", "NIK", 135, "w"), ("nama", "Nama", 150, "w"), ("umur", "Umur", 50, "center"),
            ("pekerjaan", "Pekerjaan", 160, "w"), ("pendapatan", "Pendapatan", 100, "e"),
            ("tanggungan", "Tanggungan", 80, "center")])
        bingkai.pack(fill="both", expand=True)
        self.grid_data.bind("<<TreeviewSelect>>", self.grid_pilih)

    def muat(self):
        daftar = self.app.db.semua_warga(self.var_cari.get().strip())[::-1]
        isi_grid(self.grid_data, [
            (str(w.id), (w.nik, w.nama, w.umur, w.pekerjaan, rp(w.pendapatan), w.tanggungan))
            for w in daftar])
        self.lbl_jumlah.config(text=f"{len(daftar)} data")

    def grid_pilih(self, _event=None):
        """Klik baris tabel -> isi form (seperti DataGridView.CellClick)."""
        pilih = self.grid_data.selection()
        if not pilih:
            return
        w = self.app.db.cari(int(pilih[0]))
        if w:
            self.id_terpilih = w.id
            for kode, var in self.var.items():
                var.set(str(getattr(w, kode)))

    def _baca_form(self):
        """Validasi isian lalu kembalikan objek Warga (None jika tidak valid)."""
        f = {k: v.get().strip() for k, v in self.var.items()}
        kosong = [label for kode, label, _ in FIELD_FORM if not f[kode]]
        if kosong:
            messagebox.showwarning("Data belum lengkap", "Isi dulu: " + ", ".join(kosong), parent=self)
            return None
        try:
            w = Warga.dari_form(f)
        except ValueError:
            messagebox.showwarning("Input tidak valid",
                                   "Umur, pendapatan, aset, dan tanggungan harus berupa angka bulat.", parent=self)
            return None
        if min(w.umur, w.pendapatan, w.aset, w.tanggungan) < 0:
            messagebox.showwarning("Input tidak valid", "Angka tidak boleh negatif.", parent=self)
            return None
        return w

    def _simpan(self, warga, pesan):
        try:
            self.app.db.simpan(warga)
        except sqlite3.IntegrityError:
            messagebox.showerror("NIK sudah terdaftar", "Gunakan NIK lain.", parent=self)
            return
        self.btn_bersihkan_click()
        self.app.segarkan(pesan)

    def btn_tambah_click(self):
        warga = self._baca_form()
        if warga:
            self._simpan(warga, "Data warga ditambahkan.")

    def btn_ubah_click(self):
        if not self.id_terpilih:
            messagebox.showinfo("Pilih data", "Klik salah satu baris pada tabel terlebih dahulu.", parent=self)
            return
        warga = self._baca_form()
        if warga:
            warga.id = self.id_terpilih
            self._simpan(warga, "Data warga diubah.")

    def btn_hapus_click(self):
        if not self.id_terpilih:
            messagebox.showinfo("Pilih data", "Klik salah satu baris pada tabel terlebih dahulu.", parent=self)
            return
        if messagebox.askyesno("Konfirmasi", f"Hapus data {self.var['nama'].get()}?", parent=self):
            self.app.db.hapus(self.id_terpilih)
            self.btn_bersihkan_click()
            self.app.segarkan("Data warga dihapus.")

    def btn_bersihkan_click(self):
        for var in self.var.values():
            var.set("")
        self.id_terpilih = None
        self.grid_data.selection_remove(self.grid_data.selection())


class TabKriteria(ttk.Frame):
    """Tab 'Kriteria dan Bobot': bobot dapat diubah, skala nilai ditampilkan."""

    def __init__(self, master, app):
        super().__init__(master, padding=14)
        self.app = app
        ttk.Label(self, text="Isi bobot dalam persen. Jika total bukan 100, sistem menyesuaikan secara proporsional."
                  ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))
        for c, judul in enumerate(["Kriteria", "Bobot (%)", "Skala nilai (1-5)"]):
            ttk.Label(self, text=judul, font=("Segoe UI", 10, "bold")).grid(row=1, column=c, sticky="w", padx=6, pady=4)
        self.lbl_total = ttk.Label(self, text="0", font=("Segoe UI", 10, "bold"))
        self.var = {}
        for i, k in enumerate(app.kriteria, 2):
            self.var[k.kode] = tk.StringVar()
            self.var[k.kode].trace_add("write", self._hitung_total)
            ttk.Label(self, text=k.nama).grid(row=i, column=0, sticky="w", padx=6, pady=3)
            ttk.Entry(self, textvariable=self.var[k.kode], width=10, justify="right").grid(row=i, column=1, sticky="w", padx=6)
            ttk.Label(self, text=k.keterangan(), wraplength=620, justify="left",
                      foreground=WARNA["sekunder"]).grid(row=i, column=2, sticky="w", padx=6)
        baris = len(app.kriteria) + 2
        ttk.Label(self, text="Total").grid(row=baris, column=0, sticky="w", padx=6, pady=(8, 0))
        self.lbl_total.grid(row=baris, column=1, sticky="e", padx=6, pady=(8, 0))
        ttk.Button(self, text="Simpan Bobot", command=self.btn_simpan_click).grid(
            row=baris + 1, column=1, columnspan=2, sticky="w", padx=6, pady=12)

    def _hitung_total(self, *_):
        total = 0.0
        for v in self.var.values():
            try:
                total += float(v.get().replace(",", "."))
            except ValueError:
                pass
        self.lbl_total.config(text=f"{total:.1f}")

    def muat(self):
        bobot = MetodeSAW(self.app.kriteria, self.app.db.ambil_bobot()).bobot
        for k in self.app.kriteria:
            self.var[k.kode].set(f"{bobot[k.kode] * 100:.1f}")

    def btn_simpan_click(self):
        try:
            bobot = {kode: float(v.get().replace(",", ".")) / 100 for kode, v in self.var.items()}
            if any(b < 0 for b in bobot.values()) or sum(bobot.values()) == 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Input tidak valid", "Bobot harus berupa angka 0 atau lebih, dan tidak boleh semuanya 0.", parent=self)
            return
        self.app.db.simpan_bobot(bobot)
        self.muat()
        self.app.tab_hasil.hitung()
        self.app.status.config(text="Bobot disimpan. Perankingan dihitung ulang.")


class TabHasil(ttk.Frame):
    """Tab 'Hasil Perankingan': hitung SAW, kuota, detail perhitungan, ekspor CSV."""

    def __init__(self, master, app):
        super().__init__(master, padding=8)
        self.app = app
        self.hasil, self.bobot = [], {}

        bar = ttk.Frame(self)
        bar.pack(fill="x", pady=(0, 8))
        ttk.Label(bar, text="Kuota penerima:").pack(side="left")
        self.var_kuota = tk.StringVar(value="5")
        spin = ttk.Spinbox(bar, from_=1, to=100000, width=6, textvariable=self.var_kuota, command=self.tampilkan)
        spin.pack(side="left", padx=6)
        spin.bind("<Return>", lambda e: self.tampilkan())
        ttk.Button(bar, text="Hitung SAW", command=self.btn_hitung_click).pack(side="left", padx=2)
        ttk.Button(bar, text="Detail Perhitungan", command=self.btn_detail_click).pack(side="left", padx=2)
        ttk.Button(bar, text="Ekspor CSV", command=self.btn_ekspor_click).pack(side="left", padx=2)
        self.lbl_ringkas = ttk.Label(bar, text="")
        self.lbl_ringkas.pack(side="right")

        bingkai, self.grid_hasil = buat_grid(self, [
            ("rank", "Peringkat", 80, "center"), ("nik", "NIK", 150, "w"), ("nama", "Nama", 240, "w"),
            ("v", "Nilai preferensi (V)", 150, "e"), ("keputusan", "Keputusan", 110, "center")], tinggi=18)
        bingkai.pack(fill="both", expand=True)

    def _kuota(self):
        try:
            return max(1, int(self.var_kuota.get()))
        except ValueError:
            return 5

    def hitung(self):
        saw = MetodeSAW(self.app.kriteria, self.app.db.ambil_bobot())
        self.bobot = saw.bobot
        self.hasil = saw.hitung(self.app.db.semua_warga())
        self.tampilkan()

    def tampilkan(self):
        kuota = self._kuota()
        isi_grid(self.grid_hasil,
                 [(str(h.rank), (h.rank, h.warga.nik, h.warga.nama, f"{h.v:.4f}", h.keputusan(kuota)))
                  for h in self.hasil],
                 tag=lambda i, nilai: "layak" if nilai[4] == "Layak" else "")
        layak = min(kuota, len(self.hasil))
        self.lbl_ringkas.config(text=f"{layak} layak dari {len(self.hasil)} warga")

    def btn_hitung_click(self):
        self.hitung()
        self.app.status.config(text="Perhitungan SAW selesai.")

    def btn_detail_click(self):
        if not self.hasil:
            messagebox.showinfo("Belum ada data", "Tambahkan data warga terlebih dahulu.", parent=self)
            return
        FormDetail(self.app, self.hasil, self.app.kriteria, self.bobot)

    def btn_ekspor_click(self):
        if not self.hasil:
            messagebox.showinfo("Belum ada data", "Tidak ada hasil untuk diekspor.", parent=self)
            return
        path = filedialog.asksaveasfilename(defaultextension=".csv", initialfile="hasil_spk_bansos.csv",
                                            filetypes=[("File CSV", "*.csv")], parent=self)
        if not path:
            return
        kuota = self._kuota()
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            tulis = csv.writer(f)
            tulis.writerow(["Peringkat", "NIK", "Nama", "Nilai Preferensi", "Keputusan"])
            for h in self.hasil:
                tulis.writerow([h.rank, h.warga.nik, h.warga.nama, round(h.v, 4), h.keputusan(kuota)])
        messagebox.showinfo("Berhasil", f"Hasil disimpan ke:\n{path}", parent=self)


class FormDetail(tk.Toplevel):
    """Jendela langkah perhitungan: matriks keputusan (X) dan matriks normalisasi (R)."""

    def __init__(self, master, hasil, kriteria, bobot):
        super().__init__(master)
        self.title("Detail Perhitungan SAW")
        self.geometry("1150x460")
        self.transient(master)
        tab = ttk.Notebook(self)
        tab.pack(fill="both", expand=True, padx=6, pady=6)
        for judul, kunci, fmt in [("Matriks keputusan (X)", "x", "{:d}"), ("Matriks normalisasi (R)", "r", "{:.3f}")]:
            bingkai, grid = buat_grid(tab, [("nama", "Nama", 160, "w")] + [
                (k.kode, f"{k.nama} ({bobot[k.kode] * 100:.1f}%)", 125, "center") for k in kriteria], tinggi=16)
            isi_grid(grid, [(str(i), (h.warga.nama, *[fmt.format(getattr(h, kunci)[k.kode]) for k in kriteria]))
                            for i, h in enumerate(hasil)])
            tab.add(bingkai, text=f"  {judul}  ")
        ttk.Label(self, text="r = x / nilai terbesar pada kriteria.   V = jumlah dari (bobot x r).   "
                             "Peringkat diurutkan dari V terbesar.").pack(anchor="w", padx=8, pady=(0, 8))


# Palet warna. Tambah atau ubah tema di sini (kode warna hex).
#   utama  = tombol, judul kolom, tab aktif, baris terpilih     tua   = warna utama saat ditekan
#   muda   = tab tidak aktif, status bar                        latar = latar jendela
#   kotak  = latar kotak isian dan tabel                        selang = baris tabel selang-seling
#   sorot  = baris "Layak" pada hasil perankingan
TEMA = {
    "Biru": dict(utama="#1f5aa6", tua="#174680", muda="#dbe7f5", latar="#f3f6fa", kotak="#ffffff",
                 teks="#1c2733", sekunder="#5b6b7d", garis="#b9c6d6", selang="#eef3f9", sorot="#d6f0da"),
    "Hijau": dict(utama="#1d6b4f", tua="#14503b", muda="#dcebe3", latar="#f3f7f4", kotak="#ffffff",
                  teks="#1b2a24", sekunder="#586a62", garis="#b7c9be", selang="#eef5f0", sorot="#d6f0da"),
    "Merah": dict(utama="#a4262c", tua="#7d1d22", muda="#f3dcdd", latar="#faf5f5", kotak="#ffffff",
                  teks="#2b1c1d", sekunder="#7a6163", garis="#d9bfc1", selang="#f9eeee", sorot="#d6f0da"),
    "Ungu": dict(utama="#6b3fa0", tua="#52307c", muda="#e7def2", latar="#f7f4fa", kotak="#ffffff",
                 teks="#241c2e", sekunder="#6a5f78", garis="#cdc1dc", selang="#f3eff8", sorot="#d6f0da"),
    "Oranye": dict(utama="#bc5419", tua="#97430f", muda="#fbe5d4", latar="#fbf7f3", kotak="#ffffff",
                   teks="#2e2118", sekunder="#7d6a5c", garis="#e2cdbb", selang="#faf0e8", sorot="#d6f0da"),
    "Gelap": dict(utama="#3874c2", tua="#2f62a5", muda="#2c333c", latar="#1f242b", kotak="#2a313a",
                  teks="#e6e9ee", sekunder="#9aa5b4", garis="#3b4450", selang="#262d35", sorot="#24472d"),

    # --- tema terang tambahan ---
    "Toska": dict(utama="#0f766e", tua="#0b5a54", muda="#d5ece9", latar="#f2f8f7", kotak="#ffffff",
                  teks="#15302e", sekunder="#55706d", garis="#b3d1ce", selang="#ebf5f4", sorot="#d6f0da"),
    "Langit": dict(utama="#0369a1", tua="#025581", muda="#d9edf7", latar="#f2f8fc", kotak="#ffffff",
                   teks="#12293a", sekunder="#52687a", garis="#b4d3e6", selang="#ebf4fa", sorot="#d6f0da"),
    "Navy": dict(utama="#1e3a8a", tua="#172e6e", muda="#dde3f3", latar="#f4f5fa", kotak="#ffffff",
                 teks="#1a2038", sekunder="#586080", garis="#bcc4dd", selang="#eceff8", sorot="#d6f0da"),
    "Indigo": dict(utama="#4338ca", tua="#3730a3", muda="#e1e0f7", latar="#f5f5fc", kotak="#ffffff",
                   teks="#1f1d3d", sekunder="#5f5d85", garis="#c4c2e8", selang="#eeedfa", sorot="#d6f0da"),
    "Zamrud": dict(utama="#047857", tua="#065f46", muda="#d3eee3", latar="#f1f8f5", kotak="#ffffff",
                   teks="#10302a", sekunder="#52706a", garis="#b0d4c6", selang="#eaf5f0", sorot="#d6f0da"),
    "Zaitun": dict(utama="#5f6b1f", tua="#495316", muda="#e6eac9", latar="#f8f9ee", kotak="#ffffff",
                   teks="#272b10", sekunder="#6b7048", garis="#d3d9a8", selang="#f2f4df", sorot="#d6f0da"),
    "Emas": dict(utama="#a16207", tua="#7c4a05", muda="#f6e7c4", latar="#fcf9f0", kotak="#ffffff",
                 teks="#33270c", sekunder="#7a6a45", garis="#e5d3a1", selang="#faf3de", sorot="#d6f0da"),
    "Kopi": dict(utama="#7c4a2d", tua="#5e3720", muda="#eadccf", latar="#faf6f2", kotak="#ffffff",
                 teks="#2d1f17", sekunder="#7a6657", garis="#d8c3b0", selang="#f5ede5", sorot="#d6f0da"),
    "Mawar": dict(utama="#be185d", tua="#9b1249", muda="#f8dce8", latar="#fcf5f8", kotak="#ffffff",
                  teks="#3a1426", sekunder="#80566a", garis="#e8bfd2", selang="#f9ecf2", sorot="#d6f0da"),
    "Anggur": dict(utama="#722f57", tua="#58233f", muda="#efdce7", latar="#faf5f8", kotak="#ffffff",
                   teks="#2f1424", sekunder="#7a5669", garis="#dcbfce", selang="#f6ecf1", sorot="#d6f0da"),
    "Terakota": dict(utama="#b4492d", tua="#8f3822", muda="#f5dcd3", latar="#fbf6f4", kotak="#ffffff",
                     teks="#2f1c16", sekunder="#7d6258", garis="#e2c5ba", selang="#f9eeea", sorot="#d6f0da"),
    "Laut": dict(utama="#0e7490", tua="#0a5a70", muda="#d3ebf1", latar="#f1f8fa", kotak="#ffffff",
                 teks="#112c35", sekunder="#506d77", garis="#b0d3dd", selang="#eaf5f8", sorot="#d6f0da"),
    "Baja": dict(utama="#475569", tua="#334155", muda="#e2e8f0", latar="#f5f7fa", kotak="#ffffff",
                 teks="#1e293b", sekunder="#5a687d", garis="#cbd5e1", selang="#eef2f6", sorot="#d6f0da"),
    "Monokrom": dict(utama="#2b2b2b", tua="#000000", muda="#e6e6e6", latar="#f7f7f7", kotak="#ffffff",
                     teks="#1a1a1a", sekunder="#666666", garis="#c8c8c8", selang="#f0f0f0", sorot="#d6f0da"),

    # --- tema gelap tambahan ---
    "Hutan": dict(utama="#25865b", tua="#1c6a47", muda="#26332d", latar="#18211d", kotak="#212d27",
                  teks="#e3ede7", sekunder="#93a89c", garis="#35463d", selang="#1e2924", sorot="#3d4a20"),
    "Malam": dict(utama="#7b52c9", tua="#6040a6", muda="#2f2a3d", latar="#1d1a28", kotak="#272336",
                  teks="#e9e6f2", sekunder="#a49fba", garis="#3f3a55", selang="#231f31", sorot="#24472d"),
    "Bara": dict(utama="#c2413f", tua="#9c3230", muda="#3a2526", latar="#241819", kotak="#2f2021",
                 teks="#f0e6e6", sekunder="#b39a9b", garis="#4d3436", selang="#2a1d1e", sorot="#24472d"),
    "Senja": dict(utama="#bc5419", tua="#97430f", muda="#392c22", latar="#231b15", kotak="#2e241d",
                  teks="#f1e8df", sekunder="#b5a291", garis="#4f3d30", selang="#291f19", sorot="#24472d"),
    "Samudra": dict(utama="#0d8178", tua="#0b6c64", muda="#223a3f", latar="#131f22", kotak="#1c2c30",
                    teks="#e0eef0", sekunder="#8fb0b5", garis="#2f4a50", selang="#182629", sorot="#24472d"),
    "Hitam": dict(utama="#5a6578", tua="#444e5f", muda="#1e1e1e", latar="#000000", kotak="#121212",
                  teks="#eeeeee", sekunder="#a0a0a0", garis="#333333", selang="#0c0c0c", sorot="#24472d"),
}
WARNA = {}                    # warna tema yang sedang aktif (diisi oleh FormUtama._gaya)
BERKAS_TEMA = "tema.txt"      # menyimpan pilihan tema terakhir


def tema_gelap(t):
    """True jika latar tema tergolong gelap (dipakai untuk mengelompokkan menu Tema)."""
    r, g, b = (int(t["latar"][i:i + 2], 16) for i in (1, 3, 5))
    return 0.299 * r + 0.587 * g + 0.114 * b < 128


class FormUtama(tk.Tk):
    """Form utama (seperti Form1 di VB.NET)."""

    def __init__(self):
        super().__init__()
        self.title("SPK Penerima Bantuan Sosial - Metode SAW")
        self.geometry("1180x640")
        self.minsize(1000, 560)
        self.kriteria = DAFTAR_KRITERIA
        self.opsi = {k.kode: k.pilihan for k in self.kriteria if isinstance(k, KriteriaKategori)}
        self.db = Database("bansos.db", self.kriteria)
        self.nama_tema = self._baca_tema()
        self.var_tema = tk.StringVar(value=self.nama_tema)
        self._gaya()
        self._menu()

        self.status = ttk.Label(self, text="Siap.", style="Status.TLabel", relief="sunken",
                                anchor="w", padding=(6, 2))  # StatusStrip
        self.status.pack(side="bottom", fill="x")
        self.notebook = None
        self._bangun()

    def _bangun(self):
        """Membuat tab-tab. Dipanggil saat program mulai dan setiap kali tema diganti."""
        aktif = self.notebook.index("current") if self.notebook is not None else 0
        if self.notebook is not None:
            self.notebook.destroy()
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=6, pady=6)
        self.tab_warga = TabWarga(self.notebook, self)
        self.tab_kriteria = TabKriteria(self.notebook, self)
        self.tab_hasil = TabHasil(self.notebook, self)
        self.notebook.add(self.tab_warga, text="  Data Warga  ")
        self.notebook.add(self.tab_kriteria, text="  Kriteria dan Bobot  ")
        self.notebook.add(self.tab_hasil, text="  Hasil Perankingan  ")
        self.notebook.select(aktif)
        self.tab_kriteria.muat()
        self.segarkan()

    # ---- tema warna ----
    @staticmethod
    def _baca_tema():
        try:
            with open(BERKAS_TEMA, encoding="utf-8") as f:
                nama = f.read().strip()
        except OSError:
            return "Biru"
        return nama if nama in TEMA else "Biru"

    def ganti_tema(self, nama):
        self.nama_tema = nama
        try:
            with open(BERKAS_TEMA, "w", encoding="utf-8") as f:
                f.write(nama)
        except OSError:
            pass
        self._gaya()
        self._bangun()
        self.status.config(text=f"Tema {nama} diterapkan.")

    def _gaya(self):
        t = TEMA[self.nama_tema]
        WARNA.clear()
        WARNA.update(t)
        tebal = ("Segoe UI", 10, "bold")
        self.configure(background=t["latar"])
        for opsi, nilai in [("background", t["kotak"]), ("foreground", t["teks"]),
                            ("selectBackground", t["utama"]), ("selectForeground", "white")]:
            self.option_add(f"*TCombobox*Listbox.{opsi}", nilai)  # daftar dropdown ComboBox

        g = ttk.Style(self)
        g.theme_use("clam")
        g.configure(".", font=("Segoe UI", 10), background=t["latar"], foreground=t["teks"],
                    fieldbackground=t["kotak"], bordercolor=t["garis"], troughcolor=t["latar"])
        g.configure("TLabelframe", background=t["latar"], bordercolor=t["garis"])
        g.configure("TLabelframe.Label", background=t["latar"], foreground=t["utama"], font=tebal)
        g.configure("Status.TLabel", background=t["muda"], foreground=t["teks"])
        for nama in ("TEntry", "TCombobox", "TSpinbox"):
            g.configure(nama, fieldbackground=t["kotak"], foreground=t["teks"], insertcolor=t["teks"],
                        arrowcolor=t["teks"], background=t["muda"])
        g.map("TCombobox", fieldbackground=[("readonly", t["kotak"])], foreground=[("readonly", t["teks"])],
              selectbackground=[("readonly", t["kotak"])], selectforeground=[("readonly", t["teks"])])
        g.configure("TButton", background=t["utama"], foreground="white", padding=(10, 5), relief="flat",
                    bordercolor=t["utama"], lightcolor=t["utama"], darkcolor=t["utama"], focuscolor=t["utama"])
        g.map("TButton", background=[("pressed", t["tua"]), ("active", t["tua"])],
              bordercolor=[("pressed", t["tua"]), ("active", t["tua"])])
        g.configure("TNotebook", background=t["latar"], borderwidth=0)
        g.configure("TNotebook.Tab", padding=(14, 6), background=t["muda"], foreground=t["teks"])
        g.map("TNotebook.Tab", background=[("selected", t["utama"])], foreground=[("selected", "white")])
        g.configure("Treeview", rowheight=26, background=t["kotak"], fieldbackground=t["kotak"],
                    foreground=t["teks"])
        g.map("Treeview", background=[("selected", t["utama"])], foreground=[("selected", "white")])
        g.configure("Treeview.Heading", background=t["utama"], foreground="white", font=tebal,
                    relief="flat", padding=(6, 5))
        g.map("Treeview.Heading", background=[("active", t["tua"])])
        g.configure("TScrollbar", background=t["muda"], arrowcolor=t["teks"], bordercolor=t["garis"])

    def _menu(self):
        bar = tk.Menu(self)
        menu_file = tk.Menu(bar, tearoff=0)
        menu_file.add_command(label="Isi data contoh", command=self.menu_contoh_click)
        menu_file.add_separator()
        menu_file.add_command(label="Keluar", command=self.destroy)
        bar.add_cascade(label="File", menu=menu_file)
        menu_tema = tk.Menu(bar, tearoff=0)
        for judul, gelap in [("Terang", False), ("Gelap", True)]:
            sub = tk.Menu(menu_tema, tearoff=0)
            for nama, t in TEMA.items():
                if tema_gelap(t) == gelap:
                    sub.add_radiobutton(label=nama, variable=self.var_tema, value=nama,
                                        command=lambda n=nama: self.ganti_tema(n))
            menu_tema.add_cascade(label=judul, menu=sub)
        bar.add_cascade(label="Tema", menu=menu_tema)
        menu_bantu = tk.Menu(bar, tearoff=0)
        menu_bantu.add_command(label="Tentang", command=lambda: messagebox.showinfo(
            "Tentang", "SPK Penerima Bantuan Sosial\nMetode: SAW (Simple Additive Weighting)", parent=self))
        bar.add_cascade(label="Bantuan", menu=menu_bantu)
        self.config(menu=bar)

    def menu_contoh_click(self):
        self.db.tambah_contoh(CONTOH_WARGA)
        self.segarkan(f"{len(CONTOH_WARGA)} data contoh ditambahkan.")

    def segarkan(self, pesan=None):
        """Muat ulang tabel warga dan hitung ulang perankingan."""
        self.tab_warga.muat()
        self.tab_hasil.hitung()
        if pesan:
            self.status.config(text=pesan)


# ============================================================================
# 6. MENJALANKAN APLIKASI
# ============================================================================
if __name__ == "__main__":
    try:  # tampilan tajam di layar Windows beresolusi tinggi
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    FormUtama().mainloop()