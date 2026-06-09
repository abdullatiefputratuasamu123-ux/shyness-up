from __future__ import annotations

from pathlib import Path
import shutil
import textwrap

import matplotlib.pyplot as plt
from matplotlib.patches import Circle, Ellipse, FancyArrowPatch, Polygon, Rectangle, FancyBboxPatch
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


ROOT_DIR = Path(__file__).resolve().parents[2]
OUTPUT_DOCX = ROOT_DIR / "output" / "doc" / "utstl.docx"
TEMP_DIR = ROOT_DIR / "tmp" / "docs" / "utstl_assets"

PRIMARY = "#2F4858"
SECONDARY = "#5C6B73"
SOFT = "#F4F1DE"
LINE = "#3D405B"


def set_cell_text(cell, text: str, bold: bool = False) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.name = "Calibri"
    run.font.size = Pt(11)


def shade_cell(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def configure_axes(ax, width: int = 100, height: int = 100) -> None:
    ax.set_xlim(0, width)
    ax.set_ylim(0, height)
    ax.axis("off")


def add_wrapped_text(ax, x: float, y: float, text: str, width: int = 18, size: int = 11, weight: str = "normal") -> None:
    ax.text(
        x,
        y,
        textwrap.fill(text, width=width),
        ha="center",
        va="center",
        fontsize=size,
        family="DejaVu Sans",
        color=LINE,
        weight=weight,
    )


def draw_actor(ax, x: float, y: float, label: str) -> None:
    ax.add_patch(Circle((x, y + 8), 2.2, fill=False, linewidth=1.8, edgecolor=LINE))
    ax.plot([x, x], [y + 6, y], color=LINE, linewidth=1.8)
    ax.plot([x - 3, x + 3], [y + 4, y + 4], color=LINE, linewidth=1.8)
    ax.plot([x, x - 3], [y, y - 5], color=LINE, linewidth=1.8)
    ax.plot([x, x + 3], [y, y - 5], color=LINE, linewidth=1.8)
    add_wrapped_text(ax, x, y - 10, label, width=14, size=10, weight="bold")


def draw_line(ax, start: tuple[float, float], end: tuple[float, float], arrow: bool = False, style: str = "-") -> None:
    if arrow:
        patch = FancyArrowPatch(start, end, arrowstyle="->", mutation_scale=12, linewidth=1.5, color=LINE, linestyle=style)
        ax.add_patch(patch)
    else:
        ax.plot([start[0], end[0]], [start[1], end[1]], color=LINE, linewidth=1.3, linestyle=style)


def draw_ellipse(ax, center: tuple[float, float], width: float, height: float, text: str) -> None:
    ax.add_patch(Ellipse(center, width, height, facecolor=SOFT, edgecolor=LINE, linewidth=1.5))
    add_wrapped_text(ax, center[0], center[1], text, width=20, size=10)


def draw_box(ax, x: float, y: float, width: float, height: float, text: str, rounded: bool = False, fill: str = "#FFFFFF", text_width: int = 20) -> None:
    if rounded:
        patch = FancyBboxPatch(
            (x, y),
            width,
            height,
            boxstyle="round,pad=0.02,rounding_size=2",
            linewidth=1.5,
            edgecolor=LINE,
            facecolor=fill,
        )
    else:
        patch = Rectangle((x, y), width, height, linewidth=1.5, edgecolor=LINE, facecolor=fill)
    ax.add_patch(patch)
    add_wrapped_text(ax, x + width / 2, y + height / 2, text, width=text_width, size=10)


def draw_diamond(ax, center: tuple[float, float], width: float, height: float, text: str) -> None:
    x, y = center
    points = [(x, y + height / 2), (x + width / 2, y), (x, y - height / 2), (x - width / 2, y)]
    ax.add_patch(Polygon(points, closed=True, edgecolor=LINE, facecolor="#E9F1F7", linewidth=1.5))
    add_wrapped_text(ax, x, y, text, width=14, size=9)


def draw_start(ax, x: float, y: float) -> None:
    ax.add_patch(Circle((x, y), 1.5, color=LINE))


def draw_end(ax, x: float, y: float) -> None:
    ax.add_patch(Circle((x, y), 2.3, fill=False, edgecolor=LINE, linewidth=1.5))
    ax.add_patch(Circle((x, y), 1.3, color=LINE))


def create_use_case_diagram(path: Path) -> None:
    fig, ax = plt.subplots(figsize=(14, 8))
    configure_axes(ax)
    ax.text(50, 96, "Use Case Diagram SHYNESS", ha="center", va="center", fontsize=18, weight="bold", color=PRIMARY)

    draw_actor(ax, 9, 62, "Supplier")
    draw_actor(ax, 9, 25, "Admin /\nVendor")
    draw_actor(ax, 91, 45, "Reseller /\nPelanggan")

    ax.add_patch(Rectangle((20, 10), 60, 78, fill=False, linewidth=1.8, edgecolor=PRIMARY))
    ax.text(50, 86, "Sistem SHYNESS", ha="center", va="center", fontsize=13, weight="bold", color=PRIMARY)

    use_cases = {
        "Kelola kontrak\npasok": (35, 70, 21, 10),
        "Kelola produk\ndan stok": (35, 52, 21, 10),
        "Retur barang\nyang tidak laku": (35, 32, 21, 10),
        "Kelola status\npesanan": (35, 15, 21, 10),
        "Buat pesanan\ndan checkout": (65, 70, 21, 10),
        "Pilih metode\npembayaran": (65, 52, 21, 10),
        "Lihat bukti\ntransaksi": (65, 32, 21, 10),
        "Lacak pengiriman": (65, 15, 21, 10),
    }
    for label, (x, y, w, h) in use_cases.items():
        draw_ellipse(ax, (x, y), w, h, label)

    left_links = [
        ((11, 70), (24.5, 70)),
        ((11, 60), (24.5, 54)),
        ((11, 26), (24.5, 32)),
        ((11, 23), (24.5, 15)),
    ]
    for start, end in left_links:
        draw_line(ax, start, end)

    admin_links = [
        ((11, 25), (24.5, 52)),
        ((11, 24), (24.5, 15)),
        ((11, 27), (24.5, 70)),
    ]
    for start, end in admin_links:
        draw_line(ax, start, end)

    right_links = [
        ((89, 69), (75.5, 70)),
        ((89, 54), (75.5, 52)),
        ((89, 33), (75.5, 32)),
        ((89, 18), (75.5, 15)),
    ]
    for start, end in right_links:
        draw_line(ax, start, end)

    fig.tight_layout()
    fig.savefig(path, dpi=220, bbox_inches="tight")
    plt.close(fig)


def create_activity_diagram(path: Path) -> None:
    fig, ax = plt.subplots(figsize=(10, 16))
    configure_axes(ax, width=80, height=150)
    ax.text(40, 145, "Activity Diagram Proses Transaksi SHYNESS", ha="center", va="center", fontsize=16, weight="bold", color=PRIMARY)

    draw_start(ax, 40, 137)
    draw_box(ax, 26, 127, 28, 7, "Pembeli login dan memilih produk / varian", rounded=True, fill=SOFT, text_width=24)
    draw_box(ax, 26, 116, 28, 7, "Produk ditambahkan ke keranjang", rounded=True, fill="#FDF7EC", text_width=24)
    draw_box(ax, 26, 105, 28, 7, "Checkout: pilih alamat, kupon, dan metode pembayaran", rounded=True, fill=SOFT, text_width=24)
    draw_diamond(ax, (40, 92), 22, 12, "Stok valid?")
    draw_box(ax, 26, 80, 28, 7, "Hitung subtotal, diskon, pajak, dan total", rounded=True, fill="#F3F8F2", text_width=24)
    draw_diamond(ax, (40, 67), 22, 12, "Pembayaran valid?")
    draw_box(ax, 26, 55, 28, 7, "Simpan pesanan dan buat invoice", rounded=True, fill=SOFT, text_width=24)
    draw_box(ax, 26, 44, 28, 7, "Kurangi stok dan kosongkan keranjang", rounded=True, fill="#FDF7EC", text_width=24)
    draw_box(ax, 26, 33, 28, 7, "Admin memverifikasi lalu mengubah status pesanan", rounded=True, fill="#F3F8F2", text_width=24)
    draw_box(ax, 26, 22, 28, 7, "Barang dikirim dan bukti transaksi tersimpan", rounded=True, fill=SOFT, text_width=24)
    draw_end(ax, 40, 12)

    vertical_pairs = [
        ((40, 135.5), (40, 134)),
        ((40, 127), (40, 123)),
        ((40, 116), (40, 112)),
        ((40, 105), (40, 98)),
        ((40, 86), (40, 80)),
        ((40, 74), (40, 67)),
        ((40, 61), (40, 55)),
        ((40, 55), (40, 51)),
        ((40, 44), (40, 40)),
        ((40, 33), (40, 29)),
        ((40, 22), (40, 14.3)),
    ]
    for start, end in vertical_pairs:
        draw_line(ax, start, end, arrow=True)

    draw_line(ax, (29, 92), (12, 92), arrow=True)
    draw_line(ax, (12, 92), (12, 105), arrow=True)
    add_wrapped_text(ax, 8, 99, "Tidak,\nkembali ke checkout", width=10, size=9, weight="bold")
    add_wrapped_text(ax, 52, 97, "Ya", width=6, size=9, weight="bold")

    draw_line(ax, (29, 67), (12, 67), arrow=True)
    draw_line(ax, (12, 67), (12, 105), arrow=True)
    add_wrapped_text(ax, 8, 74, "Tidak,\npilih metode lain", width=10, size=9, weight="bold")
    add_wrapped_text(ax, 52, 72, "Ya", width=6, size=9, weight="bold")

    fig.tight_layout()
    fig.savefig(path, dpi=220, bbox_inches="tight")
    plt.close(fig)


def draw_class(ax, x: float, y: float, width: float, title: str, attributes: list[str], methods: list[str]) -> None:
    title_height = 7
    attr_height = max(10, len(attributes) * 2.7 + 2)
    method_height = max(8, len(methods) * 2.7 + 2)
    total_height = title_height + attr_height + method_height

    ax.add_patch(Rectangle((x, y), width, total_height, linewidth=1.4, edgecolor=LINE, facecolor="#FFFFFF"))
    ax.add_patch(Rectangle((x, y + total_height - title_height), width, title_height, linewidth=1.4, edgecolor=LINE, facecolor="#E8EEF5"))
    ax.plot([x, x + width], [y + method_height, y + method_height], color=LINE, linewidth=1.1)
    ax.plot([x, x + width], [y + method_height + attr_height, y + method_height + attr_height], color=LINE, linewidth=1.1)

    ax.text(x + width / 2, y + total_height - title_height / 2, title, ha="center", va="center", fontsize=10, weight="bold", color=PRIMARY)
    attr_text = "\n".join(attributes)
    method_text = "\n".join(methods)
    ax.text(x + 1.2, y + method_height + attr_height - 1.2, attr_text, ha="left", va="top", fontsize=8.3, family="DejaVu Sans", color=LINE)
    ax.text(x + 1.2, y + method_height - 1.2, method_text, ha="left", va="top", fontsize=8.3, family="DejaVu Sans", color=LINE)


def create_class_diagram(path: Path) -> None:
    fig, ax = plt.subplots(figsize=(16, 10))
    configure_axes(ax, width=160, height=100)
    ax.text(80, 96, "Class Diagram Inti SHYNESS", ha="center", va="center", fontsize=18, weight="bold", color=PRIMARY)

    draw_class(ax, 4, 58, 28, "Pengguna / User",
               ["- id", "- name", "- email", "- role"],
               ["+ orders()", "+ cartItems()", "+ addresses()"])
    draw_class(ax, 38, 58, 28, "Produk / Product",
               ["- id", "- category_id", "- title", "- price", "- stock", "- status"],
               ["+ variants()", "+ reviews()"])
    draw_class(ax, 72, 58, 28, "VarianProduk",
               ["- id", "- product_id", "- size", "- color", "- price", "- stock", "- sku"],
               ["+ getFinalPrice()", "+ decrementStock(qty)"])
    draw_class(ax, 106, 58, 28, "ItemKeranjang",
               ["- user_id", "- product_id", "- variant_id", "- quantity"],
               ["+ getTotalPrice()", "+ isInStock()"])
    draw_class(ax, 4, 16, 30, "Pesanan / Order",
               ["- user_id", "- payment_option_id", "- total_price", "- tax_amount", "- discount_amount", "- status", "- invoice_number"],
               ["+ updateStatus()", "+ items()"])
    draw_class(ax, 40, 16, 28, "DetailPesanan",
               ["- order_id", "- product_id", "- variant_id", "- product_name", "- price", "- quantity"],
               ["+ getTotalPrice()"])
    draw_class(ax, 74, 16, 24, "OpsiPembayaran",
               ["- name", "- description", "- tax_percentage", "- is_active"],
               ["+ aktifUntukCheckout()"])
    draw_class(ax, 104, 16, 24, "Alamat",
               ["- label", "- recipient_name", "- phone_number", "- full_address", "- city", "- province", "- postal_code"],
               ["+ milikUser()"])
    draw_class(ax, 132, 16, 24, "KontrakPasok",
               ["- supplier", "- vendor", "- reseller", "- objek_barang", "- jumlah", "- harga", "- jenis_pembayaran", "- kebijakan_retur"],
               ["+ setujuiKontrak()", "+ ajukanRetur()"])

    relationships = [
        ((32, 72), (38, 72), "1", "0..*"),
        ((66, 72), (72, 72), "1", "0..*"),
        ((100, 72), (106, 72), "1", "0..*"),
        ((18, 58), (18, 34), "1", "0..*"),
        ((53, 58), (53, 34), "1", "0..*"),
        ((53, 16), (34, 16), "0..*", "1"),
        ((89, 58), (53, 34), "0..1", "0..*"),
        ((86, 16), (34, 16), "1", "0..*"),
        ((116, 16), (34, 16), "1", "0..*"),
        ((132, 28), (34, 28), "1", "0..*"),
    ]
    for start, end, left_label, right_label in relationships:
        draw_line(ax, start, end)
        ax.text(start[0] + 1, start[1] + 2, left_label, fontsize=8, color=PRIMARY, weight="bold")
        ax.text(end[0] - 5, end[1] + 2, right_label, fontsize=8, color=PRIMARY, weight="bold")

    ax.text(144, 12, "KontrakPasok adalah kelas rancangan tambahan\nuntuk memenuhi kebutuhan supplier-reseller-vendor.", fontsize=8.5, color=SECONDARY, ha="center")

    fig.tight_layout()
    fig.savefig(path, dpi=220, bbox_inches="tight")
    plt.close(fig)


def create_sequence_diagram(path: Path) -> None:
    fig, ax = plt.subplots(figsize=(16, 9))
    configure_axes(ax, width=160, height=100)
    ax.text(80, 95, "Sequence Diagram Checkout dan Pembayaran SHYNESS", ha="center", va="center", fontsize=18, weight="bold", color=PRIMARY)

    participants = [
        ("Pembeli", 15),
        ("Halaman Checkout", 45),
        ("OrderController", 75),
        ("CheckoutService", 105),
        ("Basis Data", 135),
    ]

    for label, x in participants:
        draw_box(ax, x - 10, 84, 20, 8, label, rounded=True, fill="#E8EEF5", text_width=16)
        draw_line(ax, (x, 84), (x, 8), style="--")

    messages = [
        (15, 45, 76, "1. Klik checkout"),
        (45, 15, 69, "2. Tampilkan keranjang, alamat, dan opsi pembayaran"),
        (15, 45, 62, "3. Isi alamat, kupon, dan metode bayar"),
        (45, 75, 55, "4. Kirim data pesanan"),
        (75, 105, 48, "5. processCheckout(...)"),
        (105, 135, 41, "6. Validasi stok, alamat, kupon, dan payment option"),
        (135, 105, 34, "7. Data valid"),
        (105, 135, 27, "8. Simpan order, detail order, update stok"),
        (135, 105, 20, "9. Kembalikan invoice & status pending"),
        (105, 75, 15, "10. Return order"),
        (75, 45, 11, "11. Redirect ke bukti transaksi"),
    ]

    for start_x, end_x, y, label in messages:
        draw_line(ax, (start_x, y), (end_x, y), arrow=True)
        ax.text((start_x + end_x) / 2, y + 2.2, label, ha="center", va="bottom", fontsize=8.5, color=LINE)

    ax.text(16, 4, "Admin kemudian memverifikasi pembayaran dan mengubah status pesanan melalui modul order.", fontsize=9, color=SECONDARY)

    fig.tight_layout()
    fig.savefig(path, dpi=220, bbox_inches="tight")
    plt.close(fig)


def add_heading(document: Document, text: str, level: int = 1) -> None:
    heading = document.add_heading(text, level=level)
    heading.style.font.name = "Calibri"


def add_body_paragraph(document: Document, text: str, bold: bool = False, italic: bool = False, align=WD_ALIGN_PARAGRAPH.JUSTIFY) -> None:
    paragraph = document.add_paragraph()
    paragraph.alignment = align
    run = paragraph.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = "Calibri"
    run.font.size = Pt(11)


def build_document(image_paths: dict[str, Path]) -> None:
    document = Document()

    section = document.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("RANCANGAN SISTEM TRANSAKSI ELEKTRONIK\nSHYNESS (Clothing Brand E-Commerce)")
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(16)

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subrun = subtitle.add_run("Dokumen UTS / Tugas Latihan")
    subrun.italic = True
    subrun.font.name = "Calibri"
    subrun.font.size = Pt(12)

    document.add_paragraph("")

    identity_table = document.add_table(rows=4, cols=2)
    identity_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    identity_table.style = "Table Grid"
    identity_data = [
        ("Nama", "Abdul Latief Putra Tuasamu"),
        ("Kelas", "Bb"),
        ("NRP", "152024124"),
        ("Mata Kuliah", "IFB-352 Transaksi Elektronik"),
    ]
    for row, (label, value) in zip(identity_table.rows, identity_data):
        shade_cell(row.cells[0], "D9E2F2")
        set_cell_text(row.cells[0], label, bold=True)
        set_cell_text(row.cells[1], value)

    add_heading(document, "1. Pendahuluan", level=1)
    add_body_paragraph(
        document,
        "Project SHYNESS merupakan aplikasi e-commerce clothing brand berbasis Laravel yang sudah memiliki fitur utama seperti autentikasi, katalog produk, varian produk, keranjang, checkout, kupon, alamat pengiriman, opsi pembayaran, order, pelacakan status, wishlist, ulasan, dan dashboard admin. Karena mata kuliah yang dikerjakan adalah Transaksi Elektronik, maka project ini sangat sesuai untuk dijadikan dasar perancangan sistem transaksi digital yang lebih lengkap."
    )
    add_body_paragraph(
        document,
        "Dokumen ini menjawab soal dengan dua pendekatan sekaligus. Pertama, menggunakan fitur yang memang sudah ada di project SHYNESS. Kedua, menambahkan rancangan pengembangan pada area kontrak supplier-reseller-vendor dan skenario POS agar solusi tetap sesuai soal walaupun modul tersebut belum sepenuhnya tersedia di source code saat ini."
    )

    add_heading(document, "2. Pemetaan Soal ke Project SHYNESS", level=1)
    mapping_table = document.add_table(rows=1, cols=3)
    mapping_table.style = "Table Grid"
    mapping_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["Kebutuhan Soal", "Kondisi di Project", "Catatan"]
    for cell, header in zip(mapping_table.rows[0].cells, headers):
        shade_cell(cell, "D9EAD3")
        set_cell_text(cell, header, bold=True)
    mapping_rows = [
        ("Produk, harga, stok, order, proses transaksi", "Sudah tersedia", "Dikelola melalui produk, varian, cart, order, dan checkout."),
        ("Jenis pembayaran", "Sudah tersedia", "Ada payment option seperti transfer bank, kartu kredit, e-wallet, virtual account, QRIS, dan COD nonaktif."),
        ("Bukti transaksi", "Sudah tersedia", "Tersedia invoice_number, detail order, dan riwayat status pesanan."),
        ("Kontrak supplier-reseller-vendor", "Rancangan pengembangan", "Ditambahkan sebagai desain proses bisnis digital di atas SHYNESS."),
        ("Retur barang yang tidak laku", "Rancangan pengembangan", "Diusulkan sebagai modul pengajuan retur berbasis kontrak pasok."),
        ("POS untuk admin dan pelanggan", "Rancangan pengembangan", "Checkout SHYNESS dijadikan dasar POS web dan ditambah opsi tunai fisik."),
    ]
    for row_data in mapping_rows:
        row = mapping_table.add_row().cells
        for idx, value in enumerate(row_data):
            set_cell_text(row[idx], value)

    add_heading(document, "3. Teori dan Rancangan Sistem", level=1)
    add_body_paragraph(
        document,
        "Secara teori, transaksi elektronik adalah proses pertukaran nilai, data, dan bukti transaksi melalui sistem digital yang menjamin kejelasan pelaku, objek, harga, cara pembayaran, dan status penyelesaian transaksi. Dalam konteks SHYNESS, alur ini diwujudkan dalam proses pemilihan produk, pengisian keranjang, validasi stok, pemilihan metode pembayaran, pembentukan order, pencatatan invoice, hingga pembaruan status pengiriman."
    )
    add_body_paragraph(
        document,
        "Model bisnis yang dirancang terdiri dari tiga pihak utama. Supplier memasok barang ke vendor SHYNESS. Vendor adalah pemilik sistem atau admin yang mengelola produk, stok, harga, kontrak, dan verifikasi pesanan. Reseller atau pelanggan melakukan pembelian produk untuk dipakai sendiri atau dijual kembali. Dengan pendekatan ini, SHYNESS dapat diposisikan bukan hanya sebagai toko online retail, tetapi juga sebagai platform transaksi elektronik yang mendukung kerja sama pasok."
    )

    add_heading(document, "3.1 Rancangan Kontrak Supplier, Reseller, dan Vendor", level=2)
    add_body_paragraph(
        document,
        "Kontrak digital pada SHYNESS dirancang sebagai dokumen elektronik yang memuat kesepakatan objek barang, jumlah, harga, jenis pembayaran, aturan pengembalian barang tidak laku, nomor order, proses transaksi, dan bukti transaksi. Jenis pembayaran dalam kontrak dibagi menjadi dua bentuk utama, yaitu cash dan TOP (Term of Payment). Cash digunakan jika pembayaran dilakukan langsung, sedangkan TOP dipakai jika reseller diberi tempo pembayaran tertentu."
    )
    add_body_paragraph(
        document,
        "Komponen kontrak yang diusulkan adalah: identitas supplier, identitas vendor, identitas reseller, daftar barang, jumlah unit, harga satuan, total transaksi, metode pembayaran, jatuh tempo, syarat retur, status kontrak, dan lampiran bukti transaksi. Bukti transaksi dapat berupa invoice dari sistem, bukti transfer, atau rekam pembayaran kasir pada POS."
    )

    add_heading(document, "3.2 Rancangan POS SHYNESS", level=2)
    add_body_paragraph(
        document,
        "Rancangan POS pada SHYNESS memanfaatkan modul checkout yang sudah ada sebagai inti transaksi. Pada sisi pelanggan, POS berbentuk checkout mandiri berbasis web: pelanggan memilih produk, varian, jumlah, alamat, kupon, dan metode pembayaran. Pada sisi admin, POS diperluas menjadi layar kasir yang dapat memilih pelanggan, memasukkan item belanja, memproses pembayaran tunai/kartu/digital, mencetak bukti transaksi, dan memperbarui status order."
    )

    io_table = document.add_table(rows=1, cols=3)
    io_table.style = "Table Grid"
    io_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    io_headers = ["Aktor", "Input", "Output"]
    for cell, header in zip(io_table.rows[0].cells, io_headers):
        shade_cell(cell, "FCE5CD")
        set_cell_text(cell, header, bold=True)
    io_rows = [
        ("Pelanggan / Reseller", "Login, pilih produk, pilih varian, jumlah, alamat, kupon, metode pembayaran", "Ringkasan belanja, total bayar, invoice, status pesanan, bukti transaksi"),
        ("Admin / Vendor", "Kelola produk, stok, varian, kupon, payment option, status pesanan, data pengiriman", "Dashboard, data order, laporan stok, histori status, bukti transaksi"),
        ("Supplier", "Data kontrak pasok, harga beli, jumlah kirim, syarat retur", "Kontrak digital, status pasokan, dokumen retur"),
    ]
    for row_data in io_rows:
        row = io_table.add_row().cells
        for idx, value in enumerate(row_data):
            set_cell_text(row[idx], value)

    add_heading(document, "3.3 Rancangan Aplikasi Pembayaran", level=2)
    add_body_paragraph(
        document,
        "Untuk menjawab soal pembayaran, SHYNESS dipetakan ke tiga kategori utama. Pertama, uang real (logam dan kertas) direpresentasikan melalui pembayaran tunai pada POS atau COD. Kedua, kartu debit dan kredit direpresentasikan melalui payment option kartu. Ketiga, uang digital direpresentasikan melalui e-wallet, QRIS, transfer bank, dan virtual account."
    )
    add_body_paragraph(
        document,
        "Pada project SHYNESS, payment option sudah mendukung perhitungan biaya tambahan atau pajak layanan per metode pembayaran. Saat checkout, sistem memvalidasi metode pembayaran yang aktif, menghitung subtotal, diskon kupon, pajak berdasarkan metode bayar, lalu membentuk total akhir. Pendekatan ini sesuai teori transaksi elektronik karena ada validasi identitas, pencatatan nominal, dan bukti transaksi yang tersimpan pada order."
    )

    payment_table = document.add_table(rows=1, cols=4)
    payment_table.style = "Table Grid"
    payment_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    pay_headers = ["Kelompok Pembayaran", "Contoh", "Implementasi pada SHYNESS", "Catatan"]
    for cell, header in zip(payment_table.rows[0].cells, pay_headers):
        shade_cell(cell, "D9D2E9")
        set_cell_text(cell, header, bold=True)
    payment_rows = [
        ("Uang real", "Tunai di kasir, COD", "Dirancang sebagai mode POS / COD", "Cocok untuk transaksi offline atau hybrid."),
        ("Kartu debit / kredit", "EDC, kartu kredit, kartu debit", "Sudah tercermin pada payment option kartu", "Perlu integrasi gateway jika ingin pembayaran real-time."),
        ("Uang digital", "E-wallet, QRIS, VA, transfer bank", "Sudah tersedia pada payment option", "Paling sesuai untuk e-commerce SHYNESS."),
    ]
    for row_data in payment_rows:
        row = payment_table.add_row().cells
        for idx, value in enumerate(row_data):
            set_cell_text(row[idx], value)

    add_heading(document, "4. Diagram UML", level=1)
    add_body_paragraph(
        document,
        "Empat diagram berikut dirancang menggunakan bahasa Indonesia agar mudah dipahami dan langsung menjelaskan hubungan proses bisnis dengan implementasi project SHYNESS. Diagram kelas menggabungkan kelas inti yang sudah ada pada project dengan satu kelas rancangan tambahan, yaitu KontrakPasok, supaya kebutuhan soal supplier-reseller-vendor tetap terwakili."
    )

    diagram_descriptions = [
        ("4.1 Use Case Diagram", image_paths["usecase"], "Use case diagram menunjukkan bahwa SHYNESS melibatkan tiga pihak utama, yaitu supplier, admin/vendor, dan reseller/pelanggan. Supplier terlibat pada kontrak pasok dan retur barang tidak laku. Admin mengelola kontrak, produk, stok, serta status pesanan. Pelanggan atau reseller berinteraksi dengan checkout, pembayaran, bukti transaksi, dan pelacakan pengiriman."),
        ("4.2 Activity Diagram", image_paths["activity"], "Activity diagram memperlihatkan alur transaksi dari login sampai pesanan selesai. Inti prosesnya adalah validasi stok dan validasi pembayaran. Jika salah satu gagal, pengguna kembali ke tahap checkout. Jika semua valid, sistem membuat order, mengurangi stok, menghasilkan invoice, lalu admin melanjutkan verifikasi dan pengiriman."),
        ("4.3 Class Diagram", image_paths["class"], "Class diagram menjelaskan struktur data utama SHYNESS. Pengguna memiliki keranjang, alamat, dan pesanan. Produk dapat memiliki banyak varian. Pesanan memiliki detail item dan terkait dengan opsi pembayaran. Kelas KontrakPasok ditambahkan sebagai rancangan pengembangan untuk mengikat hubungan supplier, vendor, dan reseller secara digital."),
        ("4.4 Sequence Diagram", image_paths["sequence"], "Sequence diagram menekankan percakapan objek saat checkout. Pembeli mengirim data pesanan dari halaman checkout ke OrderController, lalu CheckoutService melakukan validasi stok, kupon, alamat, dan opsi pembayaran. Setelah data valid, sistem menyimpan order serta detail order, memperbarui stok, lalu mengembalikan invoice sebagai bukti transaksi."),
    ]
    for heading_text, image_path, description in diagram_descriptions:
        add_heading(document, heading_text, level=2)
        document.add_picture(str(image_path), width=Inches(6.8))
        image_paragraph = document.paragraphs[-1]
        image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_body_paragraph(document, description)

    add_heading(document, "5. Kesimpulan", level=1)
    add_body_paragraph(
        document,
        "Berdasarkan analisis project, SHYNESS sudah sangat layak dijadikan dasar sistem transaksi elektronik untuk clothing brand karena telah memiliki modul inti e-commerce. Untuk memenuhi kebutuhan soal secara penuh, rancangan diperluas dengan kontrak digital supplier-reseller-vendor, fitur retur barang tidak laku, dan mode POS berbasis web. Dengan tambahan tersebut, SHYNESS dapat menangani transaksi retail, reseller, dan pasok barang dalam satu ekosistem yang terstruktur."
    )

    OUTPUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    document.save(OUTPUT_DOCX)


def main() -> None:
    TEMP_DIR.mkdir(parents=True, exist_ok=True)

    image_paths = {
        "usecase": TEMP_DIR / "usecase.png",
        "activity": TEMP_DIR / "activity.png",
        "class": TEMP_DIR / "class.png",
        "sequence": TEMP_DIR / "sequence.png",
    }

    create_use_case_diagram(image_paths["usecase"])
    create_activity_diagram(image_paths["activity"])
    create_class_diagram(image_paths["class"])
    create_sequence_diagram(image_paths["sequence"])
    build_document(image_paths)

    shutil.rmtree(TEMP_DIR, ignore_errors=True)
    print(f"Dokumen berhasil dibuat: {OUTPUT_DOCX}")


if __name__ == "__main__":
    main()
