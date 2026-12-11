const $ = id => document.getElementById(id);
const BIRU = "0000FF", FONT = "Times New Roman";
let files = [], urutan = [], foto = [], giliran = 0;

function susun() {
  let d = [...files];
  const mode = $("mode").value;
  if (mode === "angka") {
    const peta = new Map();
    d.forEach(f => { const m = f.name.match(/^(\d+)\.\w+$/); if (m) peta.set(+m[1], f); });
    return [...peta].sort((a, b) => a[0] - b[0]).map(([n, f]) => ({ n, f }));
  }
  if (mode === "nama") d.sort((a, b) => a.name.localeCompare(b.name, "id", { numeric: true }));
  return d.map((f, i) => ({ f, u: urutan[files.indexOf(f)] ?? i + 1, i }))
    .sort((a, b) => a.u - b.u || a.i - b.i)
    .map((x, i) => ({ n: i + 1, f: x.f }));
}

async function olah() {
  const id = ++giliran;
  $("buat").disabled = true;
  foto = [];
  $("pratinjau").replaceChildren();
  const daftar = susun();
  if (!daftar.length) { $("status").textContent = files.length ? "Tidak ada nama file berupa angka." : ""; return; }
  $("status").textContent = "Memproses foto...";
  try {
    const bmp = [];
    for (const x of daftar) bmp.push(await createImageBitmap(x.f, { imageOrientation: "from-image" }));
    const tegak = bmp.map(b => b.height > b.width);
    const jml = tegak.filter(Boolean).length;
    const ikut = jml * 2 === tegak.length ? tegak[0] : jml * 2 > tegak.length;
    let w = +$("lebar").value || 7.91, h = +$("tinggi").value || 5.93;
    if (ikut !== h > w) h = w * (ikut ? Math.max(w, h) / Math.min(w, h) : Math.min(w, h) / Math.max(w, h));

    const hasil = [];
    for (let i = 0; i < bmp.length; i++) {
      let src = bmp[i];
      if (tegak[i] !== ikut && src.width !== src.height) {
        const c = document.createElement("canvas");
        c.width = src.height; c.height = src.width;
        const g = c.getContext("2d");
        g.translate(c.width, 0); g.rotate(Math.PI / 2); g.drawImage(src, 0, 0);
        src = c;
      }
      const r = w / h;
      const sw = Math.min(src.width, Math.round(src.height * r));
      const sh = Math.min(src.height, Math.round(src.width / r));
      const c = document.createElement("canvas");
      c.width = sw; c.height = sh;
      const g = c.getContext("2d");
      g.fillStyle = "#fff"; g.fillRect(0, 0, sw, sh);
      g.drawImage(src, (src.width - sw) / 2, (src.height - sh) / 2, sw, sh, 0, 0, sw, sh);
      const blob = await new Promise(ok => c.toBlob(ok, "image/jpeg", 0.95));
      hasil.push({ n: daftar[i].n, f: daftar[i].f, data: await blob.arrayBuffer(), url: URL.createObjectURL(blob), w, h });
      bmp[i].close();
      if (id !== giliran) return;
    }
    foto = hasil;
    for (const x of foto) {
      const div = document.createElement("div"), img = new Image(), p = document.createElement("div");
      img.src = x.url;
      p.style.width = "100%";
      p.textContent = `${x.n}. ${x.f.name}`;
      div.append(img, p);
      if ($("mode").value !== "angka") {
        const inp = document.createElement("input");
        inp.type = "number"; inp.value = x.n; inp.ariaLabel = "Urutan " + x.f.name;
        inp.onchange = () => {
          foto.forEach(y => urutan[files.indexOf(y.f)] = y.n);
          urutan[files.indexOf(x.f)] = +inp.value + (+inp.value > x.n ? .5 : -.5);
          olah();
        };
        div.append(inp);
      }
      $("pratinjau").append(div);
    }
    $("status").textContent = `${foto.length} foto siap. Cek arah putaran dan potongannya di bawah.`;
    $("buat").disabled = false;
  } catch (e) {
    $("status").textContent = "Ada foto yang tidak bisa dibaca. Simpan ulang sebagai JPG atau PNG.";
  }
}

function perNomor(teks) {
  const m = {};
  teks.split("\n").forEach(b => {
    const x = b.match(/^\s*(\d+)\s*:(.*)$/);
    if (x) m[+x[1]] = x[2].trim().replaceAll("\\n", "\n");
  });
  return m;
}

function buatDokumen() {
  const D = docx, cm = v => Math.round(v * 566.93);
  const kolom = Math.max(1, +$("kolom").value || 2);
  let [pw, ph] = $("kertas").value === "A4" ? [21, 29.7] : [21.59, 27.94];
  const datar = $("landscape").checked, margin = +$("margin").value;
  const isi = (datar ? ph : pw) - 2 * margin, lk = cm(isi / kolom);
  const k = Math.min(1, (isi / kolom - 0.4) / foto[0].w);
  const px = v => v * k / 2.54 * 96;
  const ada = { style: D.BorderStyle.SINGLE, size: +$("tebal").value, color: BIRU };
  const nil = { style: D.BorderStyle.NIL, size: 0, color: "auto" };
  const jenis = [$("atasOn").checked && "atas", "gambar", $("bawahOn").checked && "bawah"].filter(Boolean);
  const khusus = { atas: perNomor($("atas").value), bawah: perNomor($("bawah").value) };
  const gaya = $("gaya").value;

  const paragraf = (x, j, keepNext) => {
    const opsi = { alignment: D.AlignmentType.CENTER, keepNext };
    if (!x) return new D.Paragraph(opsi);
    if (j === "gambar") return new D.Paragraph({ ...opsi, children: [new D.ImageRun({ data: x.data, transformation: { width: px(x.w), height: px(x.h) } })] });
    const teks = (khusus[j][x.n] ?? $(j + "Def").value).replaceAll("{n}", x.n);
    return new D.Paragraph({ ...opsi, children: teks.split("\n").map((t, i) =>
      new D.TextRun({ text: t, bold: $(j + "Bold").checked, break: i ? 1 : 0 })) });
  };

  const baris = [];
  for (let i = 0; i < foto.length; i += kolom) baris.push(foto.slice(i, i + kolom));
  const bph = +$("bph").value || baris.length;
  const anak = [];
  for (let i = 0; i < baris.length; i += bph) {
    if (i) anak.push(new D.Paragraph({ children: [new D.PageBreak()] }));
    const rows = baris.slice(i, i + bph).flatMap(grup => jenis.map((j, ji) => {
      const akhir = ji === jenis.length - 1;
      return new D.TableRow({ cantSplit: true, children: Array.from({ length: kolom }, (_, ci) => {
        const grid = gaya === "grid", box = gaya === "baris";
        return new D.TableCell({
          width: { size: lk, type: D.WidthType.DXA },
          verticalAlign: D.VerticalAlign.CENTER,
          borders: {
            top: grid || box && ji === 0 ? ada : nil,
            left: grid || box && ci === 0 ? ada : nil,
            bottom: grid || box && akhir ? ada : nil,
            right: grid || box && ci === kolom - 1 ? ada : nil,
          },
          children: [paragraf(grup[ci], j, !akhir)],
        });
      }) });
    }));
    anak.push(new D.Table({ rows, columnWidths: Array(kolom).fill(lk), alignment: D.AlignmentType.CENTER }));
  }

  const m = cm(margin);
  return new D.Document({
    styles: { default: { document: { run: { font: FONT, color: BIRU, size: 2 * +$("ukuran").value } } } },
    sections: [{
      properties: { page: {
        size: { width: cm(pw), height: cm(ph), orientation: datar ? D.PageOrientation.LANDSCAPE : D.PageOrientation.PORTRAIT },
        margin: { top: m, bottom: m, left: m, right: m },
      } },
      children: anak,
    }],
  });
}

$("berkas").onchange = e => { files = [...e.target.files]; urutan = []; olah(); };
$("mode").onchange = () => { urutan = []; olah(); };
function ukuranOtomatis() {
  let [w, h] = $("kertas").value === "A4" ? [21, 29.7] : [21.59, 27.94];
  const l = Math.max(1, ((($("landscape").checked ? h : w) - 2 * $("margin").value) / ($("kolom").value || 2)) - 0.4);
  $("lebar").value = l.toFixed(2);
  $("tinggi").value = (l * 0.75).toFixed(2);
  olah();
}
["kolom", "kertas", "landscape", "margin"].forEach(i => $(i).onchange = ukuranOtomatis);
$("lebar").onchange = $("tinggi").onchange = olah;

$("buat").onclick = async () => {
  try {
    const blob = await docx.Packer.toBlob(buatDokumen());
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = $("nama").value.replace(/(\.docx)?$/i, ".docx");
    a.click();
    $("status").textContent = "File Word sudah dibuat.";
  } catch (e) {
    $("status").textContent = "Gagal membuat dokumen: " + e.message;
  }
};
