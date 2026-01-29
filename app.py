import streamlit as st
import pandas as pd
import time
import os
from io import BytesIO
from datetime import datetime

st.set_page_config(page_title="Penjadwalan Kuliah (Backtracking)", layout="wide")


def load_css():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    css_path = os.path.join(base_dir, "style.css")
    if os.path.exists(css_path):
        with open(css_path, "r", encoding="utf-8") as f:
            st.markdown(f"<style>{f.read()}</style>", unsafe_allow_html=True)
    else:
        st.warning("style.css tidak ditemukan. Pastikan 1 folder dengan app.py")

load_css()

# ==========================
# DATA (10 matkul, 3 ruang, 10 slot)
# ==========================
# ==========================
# DATA PADAT (UNTUK UJI KAPASITAS)
# ==========================

DOSEN = [f"Dosen {i}" for i in range(1, 11)]
KELAS = [f"Kelas {i}" for i in range(1, 11)]

MATA_KULIAH = []

for i in range(1, 63):  # ⬅️ 44 mata kuliah (lebih dari kapasitas 40)
    MATA_KULIAH.append({
        "Kode": f"MK{i:03d}",
        "Mata Kuliah": f"Mata Kuliah {i}",
        "Dosen": DOSEN[i % len(DOSEN)],
        "Kelas": KELAS[i % len(KELAS)],
        "SKS": 2,
        "Butuh Lab": i % 3 == 0
    })

for i, mk in enumerate(MATA_KULIAH):
    mk["Dosen"] = DOSEN[i % len(DOSEN)]
    mk["Kelas"] = KELAS[i % len(KELAS)]
    mk["SKS"] = 2

matkul_terurut = sorted(
    MATA_KULIAH,
    key=lambda mk: (
        not mk["Butuh Lab"],   # LAB lebih dulu
        mk["Dosen"],           # dosen sama dikelompokkan
        mk["Kelas"]            # kelas sama dikelompokkan
    )
)   
RUANGAN = [
    {"Ruangan": "LAB_UTAMA", "Tipe": "LAB"},
    {"Ruangan": "TEORI_201", "Tipe": "TEORI"},
    {"Ruangan": "TEORI_202", "Tipe": "TEORI"},
    {"Ruangan": "TEORI_203", "Tipe": "TEORI"},
]


HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat"]

JAM = [
    "08:00",
    "10:00",
    "13:00",
    "15:00"
]
SLOT_WAKTU = [f"{h} {j}" for h in HARI for j in JAM]


def sort_matkul_padat(matkul_list):
    dosen_count = {}
    kelas_count = {}

    for mk in matkul_list:
        dosen_count[mk["Dosen"]] = dosen_count.get(mk["Dosen"], 0) + 1
        kelas_count[mk["Kelas"]] = kelas_count.get(mk["Kelas"], 0) + 1

    return sorted(
        matkul_list,
        key=lambda mk: (
            not mk["Butuh Lab"],              # LAB lebih dulu
            -dosen_count[mk["Dosen"]],        # dosen sibuk dulu
            -kelas_count[mk["Kelas"]]         # kelas padat dulu
        )
    )


# ==========================
# BACKTRACKING SOLVER
# ==========================

MAX_TRY = 200000
counter_try = 0


def solve_backtracking(idx, matkul_list, ruang_list, waktu_list, hasil):
    global counter_try
    counter_try += 1

    # ⛔ STOP JIKA TERLALU BANYAK COBA
    if counter_try > MAX_TRY:
        return False

    if idx == len(matkul_list):
        return True


    mk = matkul_list[idx]

    for w in waktu_list:
        if sum(1 for h in hasil if h["Slot Waktu"] == w) >= len(ruang_list):
            continue

        for r in ruang_list:
            if any(h["Slot Waktu"] == w and h["Ruangan"] == r["Ruangan"] for h in hasil):
                continue
            if any(h["Slot Waktu"] == w and h["Dosen"] == mk["Dosen"] for h in hasil):
                continue
            if any(h["Slot Waktu"] == w and h["Kelas"] == mk["Kelas"] for h in hasil):
                continue
            if mk["Butuh Lab"] and r["Tipe"] != "LAB":
                continue

            hasil.append({
                "Kode": mk["Kode"],
                "Mata Kuliah": mk["Mata Kuliah"],
                "Dosen": mk["Dosen"],
                "Kelas": mk["Kelas"],
                "SKS": mk["SKS"],
                "Slot Waktu": w,
                "Ruangan": r["Ruangan"],
            })

            if solve_backtracking(idx + 1, matkul_list, ruang_list, waktu_list, hasil):
                return True

            hasil.pop()

    return False


# ==========================
# HELPERS: EXCEL + HTML RENDER
# ==========================
def to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Jadwal")
    return output.getvalue()

def render_calendar(hasil: list[dict]):
    cell = {(h, j): [] for h in HARI for j in JAM}

    for item in hasil:
        slot = str(item.get("Slot Waktu", "")).strip()
        if not slot:
            continue

        slot = slot.replace(" - ", "-").replace(" -", "-").replace("- ", "-")
        if "-" in slot:
            hari, jam = slot.split("-", 1)
        else:
            parts = slot.split()
            if len(parts) < 2:
                continue
            hari, jam = parts[0], parts[1]

        hari, jam = hari.strip(), jam.strip()
        if (hari, jam) in cell:
            cell[(hari, jam)].append(item)

    header = "".join([f"<div class='hcell'>{h}</div>" for h in HARI])

    rows_html = ""
    for jam in JAM:
        row = f"<div class='tcell'><div class='time'>{jam}</div></div>"

        for hari in HARI:
            items = cell[(hari, jam)]
            if items:
                inner = ""
                for it in items:
                    inner += (
                        "<div class='card-item'>"
                        f"<div class='t'>{it.get('Mata Kuliah','')}</div>"
                        f"<div class='s'>{it.get('Kode','')} • {nama_ruangan_display(it.get('Ruangan',''))} • {it.get('Dosen','')}</div>"

                        "</div>"
                    )
            else:
                inner = "<div class='empty'>-</div>"

            row += f"<div class='cell'>{inner}</div>"

        rows_html += row

    html = f"""
    <div class="cal-grid-wrap">
      <div class="cal-grid" style="grid-template-columns: 90px repeat({len(HARI)}, 1fr);">
        <div class="corner">Jam</div>
        {header}
        {rows_html}
      </div>
    </div>
    """

    st.markdown(html, unsafe_allow_html=True)


def card_row(title, meta, tag):
    st.markdown(
        f"""
        <div class="row">
          <div>
            <div class="title">{title}</div>
            <div class="meta">{meta}</div>
          </div>
          <div class="tag">{tag}</div>
        </div>
        """,
        unsafe_allow_html=True
    )

# ==========================
# HELPER DISPLAY (UI SAJA)
# ==========================
def nama_ruangan_display(kode):
    return kode.replace("_", " ")


# ==========================
# LOGIN UI (UNISMU + NIM + Password)
# ==========================
def page_login():
    st.markdown('<div class="center">', unsafe_allow_html=True)
    st.markdown('<div class="card login-card">', unsafe_allow_html=True)

    st.markdown(
        '<div class="badge">UNIVERSITAS MUHAMMADIYAH MAKASSAR</div>',
        unsafe_allow_html=True
    )

    st.markdown('<div class="h1">Selamat datang</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="p">Masuk untuk mengakses aplikasi penyusunan jadwal mata kuliah '
        'tanpa bentrok menggunakan metode <b>Backtracking</b>.</div>',
        unsafe_allow_html=True
    )

    st.write("")

    nim = st.text_input("NIM", placeholder="Masukkan NIM")
    pw = st.text_input("Password", type="password", placeholder="Masukkan Password")

    st.write("")
    if st.button("Masuk", use_container_width=True):
        if nim.strip():
            st.session_state["login"] = nim.strip()
            st.session_state["page"] = "Dashboard"
            st.rerun()
        else:
            st.warning("NIM tidak boleh kosong.")

    st.markdown("</div></div>", unsafe_allow_html=True)


# ==========================
# SIDEBAR NAV
# ==========================
def render_sidebar():
    st.sidebar.markdown(
        """
        <div class="brand">
          <div class="t1">Sistem Penjadwalan Kuliah<br/>(Backtracking)</div>
          <div class="t2">Studi kasus: Penyusunan Jadwal → Tanpa bentrok dosen & ruangan</div>
        </div>
        """,
        unsafe_allow_html=True
    )
    st.sidebar.write("")

    pages = [
        "Dashboard",
        "Data Mata Kuliah",
        "Data Ruangan",
        "Slot Waktu",
        "Proses Backtracking",
        "Kalender Jadwal",
    ]

    current = st.session_state.get("page", "Dashboard")
    choice = st.sidebar.radio("Menu", pages, index=pages.index(current), label_visibility="collapsed")
    st.session_state["page"] = choice

    st.sidebar.write("")
    if st.sidebar.button("Logout", use_container_width=True):
        st.session_state.pop("login", None)
        st.session_state.pop("page", None)
        st.session_state.pop("hasil", None)
        st.session_state.pop("ok", None)
        st.rerun()


# ==========================
# PAGES
# ==========================
def page_dashboard():
    now_str = datetime.now().strftime("%d %b %Y, %H:%M")

    st.markdown(
        f"""
        <div class="topbar">
          <div><div class="h1">Dashboard</div></div>
          <div class="timechip">{now_str}</div>
        </div>
        """,
        unsafe_allow_html=True
    )

    st.markdown(
        """
        <div class="alert">
          <div class="t"><span>Login berhasil</span> <span class="dot">✓</span></div>
        </div>
        """,
        unsafe_allow_html=True
    )

    st.write("")
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown('<div class="badge">Penjadwalan Kuliah • Tanpa Bentrok • Backtracking</div>', unsafe_allow_html=True)
    st.markdown('<div class="h1">Aplikasi Penyusunan Jadwal Mata Kuliah Tanpa Bentrok Menggunakan Backtracking</div>', unsafe_allow_html=True)
    st.markdown(
        f'<div class="p">Login sebagai <b>{st.session_state["login"]}</b>. '
        'Aplikasi menyusun jadwal otomatis berdasarkan aturan agar tidak terjadi bentrok dosen maupun ruangan, '
        'serta memastikan mata kuliah LAB ditempatkan di ruangan LAB.</div>',
        unsafe_allow_html=True
    )
    st.markdown("</div>", unsafe_allow_html=True)

    total_mk = len(MATA_KULIAH)
    total_ruang = len(RUANGAN)
    total_slot = len(SLOT_WAKTU)
    butuh_lab = sum(1 for x in MATA_KULIAH if x["Butuh Lab"])

    st.markdown(
        f"""
        <div class="stats">
          <div class="stat"><div class="k">Mata Kuliah</div><div class="v">{total_mk}</div></div>
          <div class="stat"><div class="k">Ruangan</div><div class="v">{total_ruang}</div></div>
          <div class="stat"><div class="k">Slot Waktu</div><div class="v">{total_slot}</div></div>
          <div class="stat"><div class="k">Butuh LAB</div><div class="v">{butuh_lab}</div></div>
          <div class="stat"><div class="k">Hasil Jadwal</div><div class="v">{len(st.session_state.get("hasil", []))}</div></div>
          <div class="stat"><div class="k">Status</div><div class="v">{'OK' if st.session_state.get('ok') else '-'}</div></div>
        </div>
        """,
        unsafe_allow_html=True
    )

    st.markdown(
        """
        <div class="grid2">
          <div class="mini-card">
            <div class="tt">Alur Pemakaian</div>
            <div class="li">
              1. Cek data mata kuliah, ruangan, dan slot waktu.<br/>
              2. Jalankan proses Backtracking untuk menyusun jadwal.<br/>
              3. Lihat hasil jadwal pada kalender.<br/>
              4. Download jadwal dalam bentuk Excel.
            </div>
          </div>
          <div class="mini-card">
            <div class="tt">Quick Actions</div>
            <div class="li">Gunakan tombol cepat untuk proses & lihat hasil.</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    st.write("")
    col1, col2, col3 = st.columns(3)
    with col1:
        if st.button("Susun Jadwal", use_container_width=True):
         global call_count
    call_count = 0      # ⬅️ RESET WAJIB

    hasil = []
    ok = solve_backtracking(
        0,matkul_terurut, RUANGAN,SLOT_WAKTU, hasil
    )

    with col2:
        if st.button("Buka Kalender", use_container_width=True):
            st.session_state["page"] = "Kalender Jadwal"
            st.rerun()
    with col3:
        if st.session_state.get("hasil"):
            df = pd.DataFrame(st.session_state["hasil"])
            st.download_button(
                "Download Excel",
                data=to_excel_bytes(df),
                file_name="jadwal_backtracking.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        else:
            st.button("Download Excel", use_container_width=True, disabled=True)


def page_data_matkul():
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown('<div class="h1">Data Mata Kuliah (10)</div>', unsafe_allow_html=True)
    st.markdown('<div class="p">Daftar mata kuliah yang akan dijadwalkan.</div>', unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)

    st.markdown('<div class="data-card">', unsafe_allow_html=True)
    for mk in MATA_KULIAH:
        tag = "LAB" if mk["Butuh Lab"] else "TEORI"
        card_row(
            f'{mk["Kode"]} • {mk["Mata Kuliah"]}',
            f'Dosen: {mk["Dosen"]} • Kelas: {mk["Kelas"]} • SKS: {mk["SKS"]}',
            tag
        )
    st.markdown("</div>", unsafe_allow_html=True)


def page_data_ruang():
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown('<div class="h1">Data Ruangan</div>', unsafe_allow_html=True)
    st.markdown('<div class="p">Ruangan tersedia untuk penjadwalan.</div>', unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)

    st.markdown('<div class="data-card">', unsafe_allow_html=True)
    for r in RUANGAN:
        card_row(
        nama_ruangan_display(r["Ruangan"]),
        f'Tipe: {r["Tipe"]}',
        r["Tipe"]
    )

    st.markdown("</div>", unsafe_allow_html=True)


def page_slot_waktu():
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown('<div class="h1">Slot Waktu</div>', unsafe_allow_html=True)
    st.markdown('<div class="p">Slot yang dapat dipakai untuk penjadwalan.</div>', unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)

    st.markdown('<div class="data-card">', unsafe_allow_html=True)
    for w in SLOT_WAKTU:
        card_row(w, "Slot untuk penjadwalan", "SLOT")
    st.markdown("</div>", unsafe_allow_html=True)


def page_proses_backtracking():
    st.markdown("<div class='h1'>Proses Backtracking</div>", unsafe_allow_html=True)

    if st.button("Jalankan Backtracking", use_container_width=True):
        hasil = []
        with st.spinner("Menyusun jadwal..."):
            ok = solve_backtracking(
                0,
                matkul_terurut,
                RUANGAN,
                SLOT_WAKTU,
                hasil
            )

        # simpan ke session
        st.session_state["ok"] = ok
        st.session_state["hasil"] = hasil

    # ⬇️ AMBIL DARI SESSION, BUKAN VARIABEL LOKAL
    if "ok" in st.session_state:
        if st.session_state["ok"]:
            st.success("✅ Jadwal berhasil disusun tanpa bentrok.")
            df = pd.DataFrame(st.session_state["hasil"])
            st.dataframe(df, use_container_width=True)
        else:
            st.error("❌ Tidak ditemukan jadwal yang feasible tanpa bentrok.")



def page_kalender():
    st.markdown('<div class="card">', unsafe_allow_html=True)
    st.markdown('<div class="h1">Kalender Jadwal</div>', unsafe_allow_html=True)
    st.markdown('<div class="p">Tampilan hasil penjadwalan dalam bentuk kalender.</div>', unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)

    if not st.session_state.get("hasil"):
        st.info("Belum ada jadwal. Buka menu 'Proses Backtracking' atau klik 'Susun Jadwal' di Dashboard.")
        return

    render_calendar(st.session_state["hasil"])

    st.write("")
    df = pd.DataFrame(st.session_state["hasil"])
    st.download_button(
        "Download Jadwal (Excel)",
        data=to_excel_bytes(df),
        file_name="jadwal_backtracking.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )


# ==========================
# ROUTER
# ==========================
if "login" not in st.session_state:
    page_login()
else:
    render_sidebar()
    page = st.session_state.get("page", "Dashboard")

    if page == "Dashboard":
        page_dashboard()
    elif page == "Data Mata Kuliah":
        page_data_matkul()
    elif page == "Data Ruangan":
        page_data_ruang()
    elif page == "Slot Waktu":
        page_slot_waktu()
    elif page == "Proses Backtracking":
        page_proses_backtracking()
    elif page == "Kalender Jadwal":
        page_kalender()
