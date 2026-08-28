"use strict";

// ---------------------------------------------------------------------
// Label level judul (harus sinkron dengan LEVEL_LABEL di format_engine.py)
// ---------------------------------------------------------------------
const LEVEL_LABEL_SINGKAT = {
  bab: "BAB",
  judul_bab: "Judul Bab",
  a: "Sub A/B/C",
  num: "Sub 1/2/3",
  low: "Sub a/b/c",
  "": "Bukan judul",
};

let state = {
  namaAsal: null,
  candidates: [], // {index_paragraf, cuplikan, level, level_asli}
  berkasDipindai: null, // {name, size, lastModified} - untuk deteksi bila file diganti sesudah pindai
};

// ---------------------------------------------------------------------
// Tabs
// ---------------------------------------------------------------------
document.querySelectorAll(".tab-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".tab-btn").forEach((b) => b.classList.remove("active"));
    document.querySelectorAll(".tab-panel").forEach((p) => p.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById(btn.dataset.tab).classList.add("active");
  });
});

// ---------------------------------------------------------------------
// Preset kertas & margin
// ---------------------------------------------------------------------
document.getElementById("preset-kertas").addEventListener("change", (e) => {
  const [lebar, tinggi] = e.target.value.split(",").map(Number);
  document.querySelector('[data-field="lebar_kertas_cm"]').value = lebar;
  document.querySelector('[data-field="tinggi_kertas_cm"]').value = tinggi;
});
document.getElementById("preset-margin").addEventListener("change", (e) => {
  const [atas, bawah, kiri, kanan] = e.target.value.split(",").map(Number);
  document.querySelector('[data-field="margin_atas_cm"]').value = atas;
  document.querySelector('[data-field="margin_bawah_cm"]').value = bawah;
  document.querySelector('[data-field="margin_kiri_cm"]').value = kiri;
  document.querySelector('[data-field="margin_kanan_cm"]').value = kanan;
});

// ---------------------------------------------------------------------
// Kumpulkan pengaturan (PengaturanFormat) & data administratif dari form
// ---------------------------------------------------------------------
function bacaNilai(el) {
  if (el.type === "checkbox") return el.checked;
  if (el.type === "number") return parseFloat(el.value);
  if (el.dataset.type === "float") return parseFloat(el.value);
  return el.value;
}

function kumpulkanPengaturan() {
  const out = {};
  document.querySelectorAll("[data-field]").forEach((el) => {
    out[el.dataset.field] = bacaNilai(el);
  });
  return out;
}

function adminAktif() {
  return {
    cover: document.getElementById("admin-cover").checked,
    pernyataan: document.getElementById("admin-pernyataan").checked,
    persetujuan: document.getElementById("admin-persetujuan").checked,
    pengesahan: document.getElementById("admin-pengesahan").checked,
  };
}

function kumpulkanDataAdmin() {
  const out = {};
  document.querySelectorAll("[data-admin]").forEach((el) => {
    out[el.dataset.admin] = el.value.trim();
  });
  out.sisipkan_logo = document.getElementById("admin-sisip-logo").checked;
  return out;
}

// ---------------------------------------------------------------------
// Log & status
// ---------------------------------------------------------------------
const logEl = document.getElementById("log");
const statusEl = document.getElementById("status");

function tulisLog(teks) {
  logEl.textContent += teks + "\n";
  logEl.scrollTop = logEl.scrollHeight;
}
function setStatus(teks) {
  statusEl.textContent = teks;
}
function tampilkanToast(teks, isError = false) {
  const el = document.createElement("div");
  el.className = "toast" + (isError ? " error" : "");
  el.textContent = teks;
  document.body.appendChild(el);
  setTimeout(() => el.remove(), 5000);
}

// ---------------------------------------------------------------------
// 2. Pindai
// ---------------------------------------------------------------------
const btnScan = document.getElementById("btn-scan");
const btnProcess = document.getElementById("btn-process");
const spinner = document.getElementById("spinner");
const cardHasil = document.getElementById("card-hasil");
const tabelBody = document.querySelector("#tabel-hasil tbody");

btnScan.addEventListener("click", async () => {
  const inpFile = document.getElementById("inp-file");
  const file = inpFile.files[0];
  if (!file) {
    tampilkanToast("Pilih dokumen Word (.docx) terlebih dulu.", true);
    return;
  }

  const fd = new FormData();
  fd.append("file", file);
  fd.append("settings", JSON.stringify(kumpulkanPengaturan()));

  btnScan.disabled = true;
  spinner.hidden = false;
  setStatus("Memindai dokumen…");
  tulisLog(`Memindai: ${file.name}`);

  try {
    const resp = await fetch("/api/scan", { method: "POST", body: fd });
    const data = await resp.json();
    if (!resp.ok) throw new Error(data.error || "Gagal memindai dokumen.");

    state.namaAsal = data.nama_asal;
    state.candidates = data.candidates;
    state.berkasDipindai = { name: file.name, size: file.size, lastModified: file.lastModified };

    if (!document.getElementById("inp-output-name").value) {
      const dasar = data.nama_asal.replace(/\.docx$/i, "");
      document.getElementById("inp-output-name").value = `${dasar}_terformat.docx`;
    }

    renderTabel();
    cardHasil.hidden = false;
    btnProcess.disabled = false;

    const nBab = state.candidates.filter((k) => k.level === "bab").length;
    const nLain = state.candidates.filter((k) => k.level && k.level !== "bab").length;
    tulisLog(`Ditemukan ${data.jumlah_paragraf} paragraf, ${data.candidates.length} kandidat judul.`);
    setStatus(
      `Pemindaian selesai: ${nBab} judul BAB, ${nLain} sub-judul terdeteksi. ` +
        `Periksa tabel di bawah, lalu klik "Terapkan Format & Unduh".`
    );
  } catch (err) {
    console.error(err);
    tulisLog("Gagal memindai dokumen: " + err.message);
    setStatus("Terjadi kesalahan. Lihat catatan proses di bawah.");
    tampilkanToast(err.message, true);
  } finally {
    btnScan.disabled = false;
    spinner.hidden = true;
  }
});

// ---------------------------------------------------------------------
// 3. Tabel tinjauan
// ---------------------------------------------------------------------
function renderTabel() {
  tabelBody.innerHTML = "";
  state.candidates.forEach((k, pos) => {
    const tr = document.createElement("tr");
    tr.dataset.pos = pos;
    if (k.level) tr.classList.add("is-title");
    tr.innerHTML = `
      <td><input type="checkbox" class="row-chk"></td>
      <td>${k.index_paragraf}</td>
      <td>${escapeHtml(k.cuplikan)}</td>
      <td><span class="level-badge ${k.level ? "" : "none"}">${LEVEL_LABEL_SINGKAT[k.level || ""]}</span></td>
    `;
    tabelBody.appendChild(tr);
  });
}

function escapeHtml(s) {
  const d = document.createElement("div");
  d.textContent = s;
  return d.innerHTML;
}

document.getElementById("chk-all").addEventListener("change", (e) => {
  document.querySelectorAll(".row-chk").forEach((chk) => (chk.checked = e.target.checked));
});

document.querySelectorAll("[data-level]").forEach((btn) => {
  btn.addEventListener("click", () => {
    const levelBaru = btn.dataset.level || null;
    const terpilih = [...document.querySelectorAll(".row-chk")]
      .map((chk, idx) => (chk.checked ? idx : null))
      .filter((idx) => idx !== null);
    if (terpilih.length === 0) {
      tampilkanToast("Centang dulu satu atau beberapa baris di tabel.", true);
      return;
    }
    terpilih.forEach((pos) => {
      state.candidates[pos].level = levelBaru;
    });
    renderTabel();
    // pertahankan centang setelah render ulang
    terpilih.forEach((pos) => {
      const row = tabelBody.querySelector(`tr[data-pos="${pos}"] .row-chk`);
      if (row) row.checked = true;
    });
  });
});

// ---------------------------------------------------------------------
// 4. Terapkan & unduh
// ---------------------------------------------------------------------
btnProcess.addEventListener("click", async () => {
  if (!state.berkasDipindai) {
    tampilkanToast("Pindai dokumen terlebih dulu.", true);
    return;
  }
  const file = document.getElementById("inp-file").files[0];
  const cocok =
    file &&
    file.name === state.berkasDipindai.name &&
    file.size === state.berkasDipindai.size &&
    file.lastModified === state.berkasDipindai.lastModified;
  if (!cocok) {
    tampilkanToast(
      "Berkas yang dipilih berbeda dari yang dipindai (atau sudah dihapus dari kolom unggah). Pindai ulang dulu.",
      true
    );
    return;
  }

  const fd = new FormData();
  fd.append("file", file);
  fd.append("settings", JSON.stringify(kumpulkanPengaturan()));
  fd.append(
    "candidates",
    JSON.stringify(
      state.candidates.map((k) => ({
        index_paragraf: k.index_paragraf,
        cuplikan: k.cuplikan,
        level: k.level,
        level_asli: k.level_asli,
      }))
    )
  );

  const aktif = adminAktif();
  if (Object.values(aktif).some(Boolean)) {
    fd.append("data_admin", JSON.stringify(kumpulkanDataAdmin()));
    fd.append("halaman_admin_aktif", JSON.stringify(aktif));
    const logoFile = document.getElementById("admin-logo").files[0];
    if (logoFile) fd.append("logo", logoFile);
  }

  const namaKeluar = document.getElementById("inp-output-name").value.trim();
  if (namaKeluar) fd.append("output_filename", namaKeluar);

  btnProcess.disabled = true;
  btnScan.disabled = true;
  spinner.hidden = false;
  setStatus("Menerapkan format…");

  try {
    const resp = await fetch("/api/process", { method: "POST", body: fd });
    if (!resp.ok) {
      const data = await resp.json().catch(() => ({}));
      throw new Error(data.error || `Gagal memformat dokumen (HTTP ${resp.status}).`);
    }

    const ringkasB64 = resp.headers.get("X-Laporan-Ringkas-B64");
    if (ringkasB64) {
      try {
        const ringkas = JSON.parse(atob(ringkasB64));
        tulisLog(
          `Selesai. Paragraf isi diformat: ${ringkas.paragraf_isi_diformat}, ` +
            `judul BAB: ${ringkas.judul_bab}, sub-judul A/B/C: ${ringkas.judul_subbab_a}, ` +
            `sub-judul 1/2/3: ${ringkas.judul_subbab_angka}, ` +
            `sub-judul a/b/c: ${ringkas.judul_subbab_huruf_kecil}.`
        );
        (ringkas.pesan || []).forEach((p) => tulisLog("• " + p));
      } catch (_e) {
        /* abaikan bila header tak terbaca */
      }
    }

    const blob = await resp.blob();
    const cd = resp.headers.get("Content-Disposition") || "";
    const match = /filename="?([^"]+)"?/.exec(cd);
    const namaFile = match ? match[1] : namaKeluar || "dokumen_terformat.docx";

    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = namaFile;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);

    setStatus(`Selesai! Dokumen berhasil diformat dan diunduh sebagai: ${namaFile}`);
    tampilkanToast("Dokumen berhasil diformat dan diunduh.");
    btnProcess.disabled = false;
  } catch (err) {
    console.error(err);
    tulisLog("Gagal memformat dokumen: " + err.message);
    setStatus("Terjadi kesalahan. Lihat catatan proses di bawah.");
    tampilkanToast(err.message, true);
    btnProcess.disabled = false;
  } finally {
    btnScan.disabled = false;
    spinner.hidden = true;
  }
});
