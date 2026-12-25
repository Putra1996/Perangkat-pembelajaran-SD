/* Pengisi .docx sisi-browser untuk GitHub Pages (statis, tanpa server).
 * Mengambil berkas templat .docx dari folder output/ repo, mengganti
 * placeholder [ISI DATA: ...], lalu menambahkan halaman pengesahan
 * berisi tanda tangan guru/kepala sekolah dan cap sekolah.
 * Semua proses terjadi di browser pengguna; tidak ada data yang dikirim
 * ke server mana pun. */
(function (global) {
  "use strict";

  var EMU_PER_CM = 360000;
  var JUDUL_TTD = "HALAMAN PENGESAHAN DAN TANDA TANGAN";

  function escXml(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  }

  /* ---- Data siswa hasil impor (CSV/teks) ---- */
  function uraiBarisCsv(teks) {
    var baris = [], sekarang = [], sel = "", diDalamKutip = false;
    var s = String(teks == null ? "" : teks).replace(/^\ufeff/, "");
    for (var i = 0; i < s.length; i++) {
      var c = s[i];
      if (diDalamKutip) {
        if (c === '"') {
          if (s[i + 1] === '"') { sel += '"'; i++; }
          else diDalamKutip = false;
        } else sel += c;
      } else if (c === '"' && sel === "") diDalamKutip = true;
      else if (c === ",") { sekarang.push(sel); sel = ""; }
      else if (c === "\n" || c === "\r") {
        if (c === "\r" && s[i + 1] === "\n") i++;
        sekarang.push(sel); sel = ""; baris.push(sekarang); sekarang = [];
      } else sel += c;
    }
    if (sel !== "" || sekarang.length) { sekarang.push(sel); baris.push(sekarang); }
    return baris;
  }

  function kunciKolomSiswa(s) {
    return String(s || "").toLowerCase().replace(/[^a-z0-9]/g, "");
  }

  function validasiSiswa(lst) {
    var out = [];
    (lst || []).forEach(function (it) {
      if (typeof it === "string") it = { nama: it };
      if (!it || typeof it !== "object") return;
      var nama = String(it.nama || "").trim().slice(0, 200);
      if (!nama) return;
      var jk = String(it.jk || "").trim().toUpperCase();
      jk = jk.indexOf("L") === 0 ? "L" : (jk.indexOf("P") === 0 ? "P" : "");
      out.push({ nama: nama, nis: String(it.nis || "").trim().slice(0, 50), jk: jk });
    });
    return out.slice(0, 1000);
  }

  function labelSiswa(s) {
    var nama = String((s && s.nama) || "");
    var nis = String((s && s.nis) || "").trim();
    return nis ? (nama + " (NIS " + nis + ")") : nama;
  }

  function siswaDariBaris(rows) {
    var peta = { nama: 0, nis: 1, jk: 2 };
    var idxHeader = -1;
    var daftarKunci = {
      nama: ["nama", "name", "namapesertadidik", "namasiswa", "siswa", "pesertadidik"],
      nis: ["nis", "nisn", "nomorinduk", "noinduk", "nomor"],
      jk: ["jk", "jeniskelamin", "gender", "sex", "kelamin", "lp"]
    };
    for (var i = 0; i < rows.length; i++) {
      var cells = rows[i].map(function (c) { return String(c || "").trim(); });
      if (!cells.some(function (c) { return c; })) continue;
      var kunci = cells.map(kunciKolomSiswa);
      var cocokNama = false;
      Object.keys(daftarKunci).forEach(function (target) {
        for (var j = 0; j < kunci.length; j++) {
          if (daftarKunci[target].indexOf(kunci[j]) >= 0) {
            peta[target] = j;
            if (target === "nama") cocokNama = true;
            break;
          }
        }
      });
      if (cocokNama) idxHeader = i;
      break;
    }
    var hasil = [];
    rows.forEach(function (r, i) {
      if (i === idxHeader) return;
      function ambil(k) {
        var j = peta[k];
        return (j != null && j < r.length) ? String(r[j] || "").trim() : "";
      }
      var nama = ambil("nama");
      if (!nama) return;
      hasil.push({ nama: nama, nis: ambil("nis"), jk: ambil("jk") });
    });
    return validasiSiswa(hasil);
  }

  function uraiSiswa(teks) {
    return siswaDariBaris(uraiBarisCsv(teks));
  }

  function indeksKolomXlsx(ref) {
    var m = String(ref || "").match(/^[A-Z]+/);
    if (!m) return 0;
    var n = 0;
    for (var i = 0; i < m[0].length; i++) n = n * 26 + (m[0].charCodeAt(i) - 64);
    return n - 1;
  }

  function angkaNormalXlsx(teks) {
    var s = String(teks == null ? "" : teks).trim();
    var f = Number(s);
    if (s !== "" && isFinite(f) && Math.floor(f) === f) return String(f);
    return s;
  }

  function elemenLokal(root, nama) {
    var semua = root.getElementsByTagName("*");
    var out = [];
    for (var i = 0; i < semua.length; i++) {
      if (semua[i].localName === nama) out.push(semua[i]);
    }
    return out;
  }

  function teksSemuaT(el) {
    var ts = elemenLokal(el, "t"), s = "";
    for (var i = 0; i < ts.length; i++) s += ts[i].textContent || "";
    return s;
  }

  async function uraiSiswaXlsx(buf) {
    try {
      if (buf instanceof ArrayBuffer) buf = new Uint8Array(buf);
      var zip = await new JSZip().loadAsync(buf);
      var bersama = [];
      var fS = zip.file("xl/sharedStrings.xml");
      if (fS) {
        var docSS = new DOMParser().parseFromString(await fS.async("string"), "text/xml");
        elemenLokal(docSS, "si").forEach(function (si) { bersama.push(teksSemuaT(si)); });
      }
      var fWb = zip.file("xl/workbook.xml");
      if (!fWb) return [];
      var wb = new DOMParser().parseFromString(await fWb.async("string"), "text/xml");
      var sheets = elemenLokal(wb, "sheet");
      if (!sheets.length) return [];
      var rid = sheets[0].getAttribute("r:id") ||
        sheets[0].getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
      var rels = new DOMParser().parseFromString(await zip.file("xl/_rels/workbook.xml.rels").async("string"), "text/xml");
      var target = null;
      elemenLokal(rels, "Relationship").forEach(function (rel) {
        if (rel.getAttribute("Id") === rid) target = rel.getAttribute("Target");
      });
      if (!target) return [];
      var pathSheet = String(target).replace(/^\//, "");
      if (pathSheet.indexOf("xl/") !== 0) pathSheet = "xl/" + pathSheet;
      var fSheet = zip.file(pathSheet);
      if (!fSheet) return [];
      var docSheet = new DOMParser().parseFromString(await fSheet.async("string"), "text/xml");
      var rows = [];
      elemenLokal(docSheet, "row").forEach(function (row) {
        var cells = {}, maks = -1;
        elemenLokal(row, "c").forEach(function (c) {
          var j = indeksKolomXlsx(c.getAttribute("r"));
          var t = c.getAttribute("t") || "";
          var val = "";
          if (t === "s") {
            var vS = elemenLokal(c, "v")[0];
            var idxS = vS ? parseInt(vS.textContent, 10) : NaN;
            val = (idxS >= 0 && idxS < bersama.length) ? bersama[idxS] : "";
          } else if (t === "inlineStr") {
            val = teksSemuaT(c);
          } else {
            var v = elemenLokal(c, "v")[0];
            val = v ? angkaNormalXlsx(v.textContent) : "";
          }
          cells[j] = val;
          if (j > maks) maks = j;
        });
        if (maks >= 0) {
          var arr = [];
          for (var j2 = 0; j2 <= maks; j2++) arr.push(cells[j2] || "");
          rows.push(arr);
        }
      });
      return siswaDariBaris(rows);
    } catch (e) { return []; }
  }

  function gantiTeksSel(seg, teksBaru) {
    var regex = /<w:t[^>]*>[\s\S]*?<\/w:t>/g;
    var hasil = "", terakhir = 0, m, pertama = true;
    while ((m = regex.exec(seg)) !== null) {
      hasil += seg.slice(terakhir, m.index);
      var tagBuka = m[0].slice(0, m[0].indexOf(">") + 1);
      hasil += tagBuka + (pertama ? escXml(teksBaru) : "") + "</w:t>";
      pertama = false;
      terakhir = m.index + m[0].length;
    }
    hasil += seg.slice(terakhir);
    return hasil;
  }

  /* Isi baris Rekapitulasi (B15) dari daftar siswa: kloning baris sampel
     pertama tabel yang berkepala "Nama Peserta Didik", isi No + Nama tiap
     siswa, buang baris sampel lama. Berbasis string agar byte lain pada
     XML tidak berubah; bila struktur tak dikenal, XML asli dikembalikan. */
  function isiSiswaXml(xml, siswa) {
    try {
      if (!siswa || !siswa.length) return xml;
      var idxNama = xml.indexOf("Nama Peserta Didik");
      if (idxNama < 0) return xml;
      var awalTbl = xml.lastIndexOf("<w:tbl>", idxNama);
      if (awalTbl < 0) {
        var cocok = null, reTbl = /<w:tbl(\s[^>]*)?>/g, mm;
        while ((mm = reTbl.exec(xml)) !== null) {
          if (mm.index < idxNama) cocok = mm; else break;
        }
        if (!cocok) return xml;
        awalTbl = cocok.index;
      }
      var akhirTbl = xml.indexOf("</w:tbl>", idxNama);
      if (akhirTbl < 0) return xml;
      var seg = xml.slice(awalTbl, akhirTbl);
      var baris = [], pos = 0, mulai;
      while ((mulai = seg.indexOf("<w:tr>", pos)) >= 0) {
        var selesai = seg.indexOf("</w:tr>", mulai);
        if (selesai < 0) return xml;
        baris.push([mulai, selesai + 7]);
        pos = selesai + 7;
      }
      if (baris.length < 2) return xml;
      var templat = seg.slice(baris[1][0], baris[1][1]);
      var keluar = "";
      siswa.forEach(function (s, i) {
        var baru = templat;
        var selPos = [], p2 = 0, m2;
        while ((m2 = baru.indexOf("<w:tc>", p2)) >= 0) {
          var s2 = baru.indexOf("</w:tc>", m2);
          if (s2 < 0) break;
          selPos.push([m2, s2 + 7]);
          p2 = s2 + 7;
        }
        if (selPos.length < 2) { keluar += baru; return; }
        var teksSel = [String(i + 1), labelSiswa(s)];
        for (var k2 = 1; k2 >= 0; k2--) {
          var segSel = baru.slice(selPos[k2][0], selPos[k2][1]);
          baru = baru.slice(0, selPos[k2][0]) + gantiTeksSel(segSel, teksSel[k2]) + baru.slice(selPos[k2][1]);
        }
        keluar += baru;
      });
      var segBaru = seg.slice(0, baris[1][0]) + keluar + seg.slice(baris[baris.length - 1][1]);
      return xml.slice(0, awalTbl) + segBaru + xml.slice(akhirTbl);
    } catch (e) { return xml; }
  }

  function isiTeksXml(xml, data) {
    var reps = [
      [/\[ISI DATA: Nama Lengkap Guru[^\]]*\]/g, data.nama_guru],
      [/\[ISI DATA: Nama Lengkap\]/g, data.nama_guru],
      [/\[ISI DATA: Nama Sekolah \/ SD Negeri \.\.\.\]/g, data.nama_sekolah],
      [/SD \[ISI DATA: Nama Sekolah\]/g, data.nama_sekolah],
      [/\[ISI DATA: Nama Sekolah\]/g, data.nama_sekolah],
      [/\[ISI DATA: Alamat Lengkap Sekolah\]/g, data.alamat_sekolah],
      [/\[ISI DATA: NIP Guru\]/g, data.nip_guru],
      [/\[ISI DATA: NIP\]/g, data.nip_guru]
    ];
    var out = xml;
    reps.forEach(function (pair) {
      if (pair[1]) out = out.replace(pair[0], function () { return escXml(pair[1]); });
    });
    if (data.nama_sekolah) {
      out = out.replace(/>SATUAN PENDIDIKAN DASAR</g, function () {
        return ">" + escXml(String(data.nama_sekolah).toUpperCase()) + "<";
      });
    }
    return out;
  }

  function rPr(opts) {
    opts = opts || {};
    var s = "<w:rPr>";
    if (opts.bold) s += "<w:b/>";
    if (opts.italic) s += "<w:i/>";
    s += '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman"/>';
    if (opts.size) s += '<w:sz w:val="' + opts.size + '"/><w:szCs w:val="' + opts.size + '"/>';
    return s + "</w:rPr>";
  }

  function para(segs, opts) {
    opts = opts || {};
    var pPr = "";
    if (opts.style || opts.align) {
      pPr = "<w:pPr>";
      if (opts.style) pPr += '<w:pStyle w:val="' + opts.style + '"/>';
      if (opts.align) pPr += '<w:jc w:val="' + opts.align + '"/>';
      pPr += "</w:pPr>";
    }
    var runs = "";
    (segs || []).forEach(function (seg) {
      if (seg.br) { runs += "<w:r><w:br/></w:r>"; return; }
      runs += "<w:r>" + rPr(seg) + '<w:t xml:space="preserve">' + escXml(seg.t) + "</w:t></w:r>";
    });
    return "<w:p>" + pPr + runs + "</w:p>";
  }

  function drawingXml(rid, nama, wPx, hPx, lebarCm, docPrId) {
    var cx = Math.round(lebarCm * EMU_PER_CM);
    var cy = Math.max(1, Math.round(cx * (hPx / Math.max(wPx, 1))));
    return '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      '<wp:docPr id="' + docPrId + '" name="' + escXml(nama) + '"/>' +
      '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic><pic:nvPicPr><pic:cNvPr id="' + (docPrId + 500) + '" name="' + escXml(nama) + '"/>' +
      '<pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  }

  function selXml(inner, shade) {
    var tcPr = '<w:tcPr><w:tcW w:w="4536" w:type="dxa"/>';
    if (shade) tcPr += '<w:shd w:val="clear" w:color="auto" w:fill="' + shade + '"/>';
    tcPr += "</w:tcPr>";
    return "<w:tc>" + tcPr + inner + "</w:tc>";
  }

  function bangunHalamanTTD(data, selGambar) {
    /* selGambar: daftar entri {rid, nama, w, h, lebarCm, docPrId, kosongText} per sel */
    var x = "";
    x += "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>";
    x += para([{ t: JUDUL_TTD }], { style: "Heading1" });
    var kota = (data.kota_tanda_tangan || "").trim();
    var tanggal = (data.tanggal_tanda_tangan || "").trim();
    if (kota || tanggal) {
      x += para([{ t: [kota, tanggal].filter(Boolean).join(", "), size: 20 }], { align: "right" });
    }
    x += para([{ t: "Perangkat pembelajaran ini disahkan dan ditandatangani oleh kepala sekolah dan guru pengampu. Gambar tanda tangan dan cap sekolah diimpor melalui halaman web pengisian data dan dapat diganti sewaktu-waktu.", italic: true, size: 18 }]);
    var borders = "<w:tblBorders>" +
      ["top", "left", "bottom", "right", "insideH", "insideV"].map(function (s) {
        return '<w:' + s + ' w:val="single" w:sz="4" w:space="0" w:color="548235"/>';
      }).join("") + "</w:tblBorders>";
    var barisJudul = "<w:tr>" +
      selXml(para([{ t: "Mengetahui,", bold: true, size: 20 }, { br: true }, { t: "Kepala Sekolah", bold: true, size: 20 }], { align: "center" }), "D9E1F2") +
      selXml(para([{ t: "Guru Pengampu", bold: true, size: 20 }], { align: "center" }), "D9E1F2") +
      "</w:tr>";
    function selGambarXml(entri) {
      var dalam = "";
      entri.forEach(function (e) {
        if (e.rid) dalam += "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr>" +
          drawingXml(e.rid, e.nama, e.w, e.h, e.lebarCm, e.docPrId) + "</w:p>";
        else dalam += para([{ t: e.kosongText, italic: true, size: 18 }], { align: "center" });
      });
      return selXml(dalam || para([{ t: "", size: 20 }]));
    }
    var barisGambar = "<w:tr>" + selGambarXml(selGambar.kepala) + selGambarXml(selGambar.guru) + "</w:tr>";
    function selNama(nama, nip, kosong) {
      var dalam = para([{ t: nama || kosong, bold: true, size: 20 }], { align: "center" });
      if (nip) dalam += para([{ t: "NIP. " + nip, size: 20 }], { align: "center" });
      return selXml(dalam);
    }
    var barisNama = "<w:tr>" +
      selNama((data.nama_kepala_sekolah || "").trim(), (data.nip_kepala_sekolah || "").trim(), "[ISI DATA: Nama Kepala Sekolah]") +
      selNama((data.nama_guru || "").trim(), (data.nip_guru || "").trim(), "[ISI DATA: Nama Guru]") +
      "</w:tr>";
    x += "<w:tbl><w:tblPr><w:tblW w:w=\"9072\" w:type=\"dxa\"/>" + borders +
      "<w:tblLook w:val=\"04A0\" w:firstRow=\"1\" w:noHBand=\"1\"/></w:tblPr>" +
      "<w:tblGrid><w:gridCol w:w=\"4536\"/><w:gridCol w:w=\"4536\"/></w:tblGrid>" +
      barisJudul + barisGambar + barisNama + "</w:tbl>";
    x += para([{ t: "Catatan: halaman ini dibuat otomatis dari data yang diisi pada halaman web. Untuk mengubah nama, NIP, tanda tangan, atau cap, isi ulang formulir lalu buat kembali dokumennya.", italic: true, size: 18 }]);
    return x;
  }

  function pastikanNamespace(xml) {
    var kebutuhan = [
      ["wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"],
      ["a", "http://schemas.openxmlformats.org/drawingml/2006/main"],
      ["pic", "http://schemas.openxmlformats.org/drawingml/2006/picture"]
    ];
    var mulai = xml.indexOf("<w:document");
    if (mulai < 0) return xml;
    var akhirTag = xml.indexOf(">", mulai);
    var tag = xml.slice(mulai, akhirTag);
    var tambahan = "";
    kebutuhan.forEach(function (pair) {
      if (tag.indexOf("xmlns:" + pair[0] + "=") < 0) {
        tambahan += ' xmlns:' + pair[0] + '="' + pair[1] + '"';
      }
    });
    if (!tambahan) return xml;
    return xml.slice(0, akhirTag) + tambahan + xml.slice(akhirTag);
  }

  /* imgs: { ttd_guru?: {buf, ext, w, h}, ttd_kepala?: {...}, cap_sekolah?: {...} } */
  async function buatDocxTerisi(bufTemplate, data, imgs) {
    if (!global.JSZip) throw new Error("Pustaka ZIP dokumen belum termuat.");
    var zip = await new global.JSZip().loadAsync(bufTemplate);

    // 1) Ganti placeholder teks di document/header/footer
    var namaFileXml = Object.keys(zip.files).filter(function (n) {
      return /^word\/(document|header\d*|footer\d*)\.xml$/.test(n);
    });
    for (var i0 = 0; i0 < namaFileXml.length; i0++) {
      var xml0 = await zip.file(namaFileXml[i0]).async("string");
      zip.file(namaFileXml[i0], isiTeksXml(xml0, data));
    }

    // 1b) Data siswa (bila diimpor): baris Rekapitulasi (B15) + total
    //     peserta didik pada kehadiran Jurnal Mengajar Harian
    var daftarSiswa = validasiSiswa((data && data.siswa) || []);
    if (daftarSiswa.length) {
      var xmlSiswa = await zip.file("word/document.xml").async("string");
      xmlSiswa = xmlSiswa.split("dari ..... peserta didik").join("dari " + daftarSiswa.length + " peserta didik");
      xmlSiswa = isiSiswaXml(xmlSiswa, daftarSiswa);
      zip.file("word/document.xml", xmlSiswa);
    }

    // 2) Halaman pengesahan + gambar (bila belum ada)
    var docXml = await zip.file("word/document.xml").async("string");
    var adaGambar = imgs && (imgs.ttd_guru || imgs.ttd_kepala || imgs.cap_sekolah);
    if (docXml.indexOf(JUDUL_TTD) < 0 && (adaGambar || data.nama_guru || data.nama_kepala_sekolah)) {
      var rels = await zip.file("word/_rels/document.xml.rels").async("string");
      var ids = (rels.match(/Id="rId(\d+)"/g) || []).map(function (s) {
        return parseInt(s.replace(/\D/g, ""), 10);
      });
      var ridBerikut = (ids.length ? Math.max.apply(null, ids) : 0) + 1;
      var docPrId = 101;
      var entriKepala = [];
      var entriGuru = [];
      var daftar = [
        ["ttd_kepala", entriKepala, 3.2, "[gambar tanda tangan kepala sekolah]"],
        ["cap_sekolah", entriKepala, 3.4, "[gambar cap sekolah]"],
        ["ttd_guru", entriGuru, 3.2, "[gambar tanda tangan guru]"]
      ];
      var contentTypes = await zip.file("[Content_Types].xml").async("string");
      var relsBaru = "";
      daftar.forEach(function (item) {
        var kunci = item[0], wadah = item[1], lebar = item[2], kosong = item[3];
        var img = imgs ? imgs[kunci] : null;
        if (!img) { wadah.push({ kosongText: kosong }); return; }
        var ext = (img.ext || "png").toLowerCase();
        var berkasMedia = "word/media/web_" + kunci + "." + ext;
        zip.file(berkasMedia, img.buf);
        var rid = "rId" + ridBerikut++;
        relsBaru += '<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/web_' + kunci + "." + ext + '"/>';
        if (contentTypes.indexOf('Extension="' + ext + '"') < 0) {
          var ct = ext === "jpg" ? "jpeg" : ext;
          contentTypes = contentTypes.replace("</Types>",
            '<Default Extension="' + ext + '" ContentType="image/' + ct + '"/></Types>');
        }
        wadah.push({ rid: rid, nama: "web_" + kunci, w: img.w || 800, h: img.h || 400, lebarCm: lebar, docPrId: docPrId++ });
      });
      if (relsBaru) {
        zip.file("word/_rels/document.xml.rels",
          rels.replace("</Relationships>", relsBaru + "</Relationships>"));
        zip.file("[Content_Types].xml", contentTypes);
      }
      docXml = await zip.file("word/document.xml").async("string");
      docXml = pastikanNamespace(docXml);
      var halaman = bangunHalamanTTD(data, { kepala: entriKepala, guru: entriGuru });
      var idxSect = docXml.lastIndexOf("<w:sectPr");
      if (idxSect >= 0) docXml = docXml.slice(0, idxSect) + halaman + docXml.slice(idxSect);
      else docXml = docXml.replace("</w:body>", halaman + "</w:body>");
      zip.file("word/document.xml", docXml);
    }
    return await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  }

  global.buatDocxTerisi = buatDocxTerisi;
  global.isiTeksXmlBrowser = isiTeksXml;
  global.uraiSiswaBrowser = uraiSiswa;
  global.isiSiswaXmlBrowser = isiSiswaXml;
  global.validasiSiswaBrowser = validasiSiswa;
  global.labelSiswaBrowser = labelSiswa;
  global.uraiSiswaXlsxBrowser = uraiSiswaXlsx;
  global.JUDUL_TTD_BROWSER = JUDUL_TTD;

  /* ----------------------------- Antarmuka browser ----------------------------- */
  if (typeof document === "undefined") return;

  var TEMPLATE_BASES = [
    "https://raw.githubusercontent.com/Putra1996/Perangkat-pembelajaran-SD/refs/heads/main/output/",
    "https://raw.githubusercontent.com/Putra1996/Perangkat-pembelajaran-SD/refs/heads/arena/17a24385-perangkat-pembelajaran-sd/output/"
  ];
  var KOLOM_DATA = ["nama_sekolah", "alamat_sekolah", "nama_guru", "nip_guru",
    "nama_kepala_sekolah", "nip_kepala_sekolah", "kota_tanda_tangan", "tanggal_tanda_tangan"];

  function $(id) { return document.getElementById(id); }

  function muatTersimpan() {
    try {
      var simpanan = JSON.parse(localStorage.getItem("dataGuruWeb") || "{}");
      KOLOM_DATA.forEach(function (k) { if (simpanan[k]) $(k).value = simpanan[k]; });
    } catch (e) { /* abaikan */ }
  }

  async function ambilGambar(id) {
    var f = $(id).files && $(id).files[0];
    if (!f) return null;
    var buf = await f.arrayBuffer();
    var ext = (f.name.split(".").pop() || "png").toLowerCase();
    if (ext === "jpg") ext = "jpg"; else if (ext !== "png" && ext !== "jpeg") ext = "png";
    var w = 800, h = 400;
    try {
      var bmp = await createImageBitmap(f);
      w = bmp.width; h = bmp.height;
      if (bmp.close) bmp.close();
    } catch (e) { /* pakai rasio default */ }
    return { buf: buf, ext: ext, w: w, h: h };
  }

  async function ambilTemplate(namaBerkas) {
    var terakhir = null;
    for (var i = 0; i < TEMPLATE_BASES.length; i++) {
      var resp = await fetch(TEMPLATE_BASES[i] + encodeURIComponent(namaBerkas));
      if (resp.ok) return await resp.arrayBuffer();
      terakhir = new Error("HTTP " + resp.status + " untuk " + namaBerkas);
    }
    throw terakhir || new Error("Templat tidak ditemukan: " + namaBerkas);
  }

  function bangunKatalogUI() {
    var kat = $("katalog");
    var groups = global.GROUPS || [];
    var total = 0;
    groups.forEach(function (g, gi) {
      var d = document.createElement("details");
      if (gi < 3) d.open = true;
      var s = document.createElement("summary");
      s.textContent = g.judul + " (" + g.items.length + ")";
      d.appendChild(s);
      var box = document.createElement("div");
      box.className = "items";
      var precentang = g.id === "pjok" || g.id === "pai" || String(g.id).indexOf("guru-") === 0;
      g.items.forEach(function (it) {
        total++;
        var lab = document.createElement("label");
        var cb = document.createElement("input");
        cb.type = "checkbox"; cb.className = "dev"; cb.value = it.file; cb.dataset.grup = g.id; cb.checked = precentang;
        cb.addEventListener("change", hitung);
        lab.appendChild(cb);
        lab.appendChild(document.createTextNode(it.label));
        box.appendChild(lab);
      });
      d.appendChild(box);
      kat.appendChild(d);
    });
    $("total").textContent = total;
    hitung();
  }

  function hitung() {
    $("hitung").textContent = document.querySelectorAll(".dev:checked").length + " dokumen dipilih.";
  }

  var siswaState = [];

  function perbaruiInfoSiswa() {
    var el = $("siswaInfo");
    if (!el) return;
    if (siswaState.length) {
      el.textContent = "Terbaca " + siswaState.length + " siswa (pertama: " + siswaState[0].nama + "). Nama akan mengisi baris Rekapitulasi (B15) dan jumlah peserta didik pada kehadiran jurnal di semua dokumen yang dibuat.";
    } else {
      el.textContent = "Belum ada data siswa. Klik Unduh Template untuk berkas XLSX-nya, isi kolom Nama/NIS/JK di Excel/Sheets, lalu unggah kembali di sini (CSV juga diterima). Nama hasil impor akan mengisi baris Rekapitulasi (B15, dengan NIS bila ada) dan jumlah peserta didik pada kehadiran jurnal; data hanya tersimpan di browser ini.";
    }
  }

  function simpanSiswaWeb() {
    try { localStorage.setItem("dataSiswaWeb", JSON.stringify(siswaState)); } catch (e) { /* abaikan */ }
    perbaruiInfoSiswa();
  }

  function isiTeksSiswa() {
    var teks = $("siswa_teks");
    if (teks) {
      teks.value = siswaState.map(function (s) {
        return s.nis ? (s.nama + "," + s.nis + (s.jk ? "," + s.jk : "")) : s.nama;
      }).join("\n");
    }
  }

  function pasangSiswaUI() {
    try { siswaState = validasiSiswa(JSON.parse(localStorage.getItem("dataSiswaWeb") || "[]")); } catch (e) { siswaState = []; }
    var teks = $("siswa_teks");
    isiTeksSiswa();
    perbaruiInfoSiswa();
    var btn = $("btnSiswa");
    if (btn) btn.addEventListener("click", function () {
      siswaState = uraiSiswa(teks ? teks.value : "");
      simpanSiswaWeb();
    });
    var btnK = $("btnSiswaKosong");
    if (btnK) btnK.addEventListener("click", function () {
      siswaState = [];
      if (teks) teks.value = "";
      simpanSiswaWeb();
    });
    var berkas = $("siswa_file");
    if (berkas) berkas.addEventListener("change", function () {
      var f = berkas.files && berkas.files[0];
      if (!f) return;
      var reader = new FileReader();
      if (/\.xlsx$/i.test(f.name)) {
        reader.onload = function () {
          uraiSiswaXlsx(reader.result).then(function (lst) {
            siswaState = lst;
            isiTeksSiswa();
            simpanSiswaWeb();
          });
        };
        reader.readAsArrayBuffer(f);
      } else {
        reader.onload = function () {
          if (teks) teks.value = String(reader.result || "");
          siswaState = uraiSiswa(teks ? teks.value : "");
          simpanSiswaWeb();
        };
        reader.readAsText(f);
      }
    });
  }

  function pasangUI() {
    $("btnPdf").addEventListener("click", buatPdf);
    bangunKatalogUI();
    pasangSiswaUI();
    try {
      var simpanan = JSON.parse(localStorage.getItem("dataGuruWeb") || "{}");
      KOLOM_DATA.forEach(function (k) { if (simpanan[k]) $(k).value = simpanan[k]; });
    } catch (e) { /* abaikan */ }
    document.querySelectorAll("[data-pilih]").forEach(function (btn) {
      btn.addEventListener("click", function () {
        var mode = btn.dataset.pilih;
        document.querySelectorAll(".dev").forEach(function (cb) {
          if (mode === "semua") cb.checked = true;
          else if (mode === "bersih") cb.checked = false;
          else if (mode === "gurukelas") cb.checked = cb.dataset.grup.indexOf("guru-") === 0;
          else cb.checked = cb.dataset.grup === mode;
        });
        hitung();
      });
    });
    ["ttd_guru", "cap_sekolah", "ttd_kepala"].forEach(function (k) {
      $(k).addEventListener("change", function (e) {
        var f = e.target.files[0];
        var img = $("pv_" + k);
        if (f && img) { img.src = URL.createObjectURL(f); img.style.display = "inline-block"; }
      });
    });
    $("form").addEventListener("submit", async function (ev) {
      ev.preventDefault();
      var status = $("status");
      var btn = $("btnBuat");
      var dipilih = Array.prototype.map.call(document.querySelectorAll(".dev:checked"), function (c) { return c.value; });
      if (!dipilih.length) { status.innerHTML = '<span class="err">Centang dulu minimal 1 perangkat.</span>'; return; }
      var data = {};
      KOLOM_DATA.forEach(function (k) { data[k] = ($(k).value || "").trim(); });
    data.siswa = siswaState;
      if (!data.nama_sekolah || !data.nama_guru) {
        status.innerHTML = '<span class="err">Nama sekolah dan nama guru wajib diisi.</span>'; return;
      }
      try { localStorage.setItem("dataGuruWeb", JSON.stringify(data)); } catch (e) { /* abaikan */ }
      btn.disabled = true;
      try {
        status.textContent = "Menyiapkan gambar…";
        var imgs = {
          ttd_guru: await ambilGambar("ttd_guru"),
          ttd_kepala: await ambilGambar("ttd_kepala"),
          cap_sekolah: await ambilGambar("cap_sekolah")
        };
        var zipOut = new global.JSZip();
        for (var i = 0; i < dipilih.length; i++) {
          status.textContent = "Membuat " + (i + 1) + "/" + dipilih.length + ": " + dipilih[i] + " …";
          var template = await ambilTemplate(dipilih[i]);
          var hasil = await buatDocxTerisi(template, data, imgs);
          zipOut.file(dipilih[i], hasil);
        }
        status.textContent = "Menyusun ZIP…";
        var blob = await zipOut.generateAsync({ type: "blob" });
        var a = document.createElement("a");
        a.href = URL.createObjectURL(blob);
        a.download = "perangkat-pembelajaran-terisi.zip";
        document.body.appendChild(a); a.click(); a.remove();
        status.innerHTML = '<span class="ok">Selesai — ZIP berisi ' + dipilih.length + ' dokumen terunduh. Selamat memakai!</span>';
      } catch (e) {
        status.innerHTML = '<span class="err">Gagal: ' + (e && e.message ? e.message : e) + '</span>';
      } finally {
        btn.disabled = false;
      }
    });
  }

  /* ----------------------------- Pembuatan PDF (cetak) ----------------------------- */
  var judulAsliPdf = null;

  function ukuranPagePdf() {
    var teks = "Letter";
    var sec = document.querySelector("#pdfArea .docx-wrapper section");
    if (sec) {
      var gaya = sec.getAttribute("style") || "";
      var mw = gaya.match(/width:\s*([\d.]+)pt/);
      var mh = gaya.match(/min-height:\s*([\d.]+)pt/);
      if (mw && mh) {
        teks = (parseFloat(mw[1]) * 25.4 / 72).toFixed(1) + "mm " +
               (parseFloat(mh[1]) * 25.4 / 72).toFixed(1) + "mm";
      }
    }
    return teks;
  }

  function setUkuranPagePdf() {
    var st = document.getElementById("pdfPageSize");
    if (st) st.remove();
    st = document.createElement("style");
    st.id = "pdfPageSize";
    st.textContent = "@page{size:" + ukuranPagePdf() + ";margin:0}";
    document.head.appendChild(st);
  }

  function bersihPdf() {
    var area = $("pdfArea");
    if (area) { area.innerHTML = ""; area.classList.remove("pdf-tampil"); }
    var st = document.getElementById("pdfPageSize");
    if (st) st.remove();
    if (judulAsliPdf) { document.title = judulAsliPdf; judulAsliPdf = null; }
  }

  /* CSS tambahan apa pun yang disuntikkan docx-preview ke <body> halaman ini
     dikumpulkan agar ikut ke jendela cetak (selebihnya CSS docx-preview sudah
     berada di dalam area render sebagai elemen <style>). */
  function kumpulkanCssDocx() {
    var terlihat = {}, daftar = [];
    var styles = document.body ? document.body.querySelectorAll("style") : [];
    Array.prototype.forEach.call(styles, function (st) {
      var t = st.textContent || "";
      if (t && !terlihat[t]) { terlihat[t] = true; daftar.push(t); }
    });
    return daftar.join("\n");
  }

  function sectionLandscape(s) {
    var gaya = (s && s.getAttribute("style")) || "";
    var mw = gaya.match(/width:\s*([\d.]+)pt/);
    var mh = gaya.match(/min-height:\s*([\d.]+)pt/);
    return !!(mw && mh && parseFloat(mw[1]) > parseFloat(mh[1]));
  }

  function bangunHtmlCetak(area) {
    if (area.querySelectorAll) {
      Array.prototype.forEach.call(area.querySelectorAll("section.docx"), function (s) {
        if (sectionLandscape(s)) s.classList.add("halaman-landscape");
      });
    }
    var ukuranTxt = ukuranPagePdf();
    var bagianUkuran = ukuranTxt.split(" ");
    var hMm = (bagianUkuran.length === 2 && /mm$/.test(bagianUkuran[1])) ? bagianUkuran[1] : "279.4mm";
    var css =
      "html,body{margin:0;padding:0;background:#fff}" +
      "@page{size:" + ukuranTxt + ";margin:0}" +
      "@page jurnal-landscape{size:A4 landscape;margin:0}" +
      ".docx-wrapper{background:transparent!important;padding:0!important;align-items:flex-start!important}" +
      ".docx-wrapper>section.docx{box-shadow:none!important;margin:0!important;page-break-after:always;break-after:page}" +
      ".docx-wrapper>section.docx:last-child{page-break-after:auto;break-after:auto}" +
      /* Chrome memecah (fragmentasi) section flex lintas halaman saat
         mencetak dan mengabaikan break-inside/overflow pada kontainer flex —
         itulah sebabnya baris tabel tetap terbelah dan teks menempel tepi
         atas halaman lanjutan walau section sudah dikunci tingginya.
         Karena itu section DIPAKSA display:block di media cetak (fragmentasi
         block dihormati Chrome) DAN dikunci tingginya tepat setinggi halaman
         @page dikurangi 1 mm dengan overflow hidden. Lebar konten tidak
         berubah: 1 mm diambil dari padding bawah section (3 cm); kelebihan
         ukur beberapa baris terserap padding bawah. Footer dipasang absolut
         di dasar section agar tetap di tempatnya pada layout block. */
      "@media print{" +
      ".docx-wrapper{display:block!important}" +
      ".docx-wrapper table{table-layout:fixed!important;max-width:100%!important;margin-left:auto!important;margin-right:auto!important}" +
      ".docx-wrapper td,.docx-wrapper th{overflow-wrap:break-word!important}" +
      ".docx-wrapper tr{break-inside:avoid!important;page-break-inside:avoid!important}" +
      "section.docx{display:block!important;height:calc(" + hMm + " - 1mm)!important;min-height:0!important;" +
      "padding-bottom:calc(3cm - 1mm)!important;overflow:hidden!important;" +
      "break-inside:avoid!important;page-break-inside:avoid!important;box-decoration-break:clone!important;-webkit-box-decoration-break:clone!important}" +
      "section.docx>footer{position:absolute!important;left:0!important;right:0!important;bottom:1.2cm!important}" +
      /* Section landscape (tabel jurnal): halaman A4 landscape tersendiri dan
         kontennya dibiarkan mengalir lintas halaman landscape (bukan dikunci
         setinggi halaman portrait) agar tabel panjang tidak terpotong;
         padding bawah mengikuti margin section aslinya (1,8 cm). */
      "section.docx.halaman-landscape{page:jurnal-landscape;height:auto!important;min-height:0!important;overflow:visible!important;padding-bottom:1.8cm!important}" +
      ".docx-wrapper *{-webkit-print-color-adjust:exact;print-color-adjust:exact}}";
    return "<!DOCTYPE html><html lang=\"id\"><head><meta charset=\"utf-8\">" +
      "<title>Perangkat Pembelajaran</title>" +
      "<style>" + kumpulkanCssDocx() + "</style>" +
      "<style>" + css + "</style>" +
      "</head><body>" + area.innerHTML + "</body></html>";
  }

  /* Sesuaikan section yang meluap dari halamannya sebelum mencetak.
     Pengukuran dilakukan pada EMULASI layout cetak yang sama persis dengan
     @media print (wrapper & section block, tinggi section dikunci setinggi
     halaman, footer absolut, tabel table-layout fixed): suntikkan <style>
     emulasi, ukur peluapan tiap section terhadap AREA KONTENNYA (tinggi
     kotak dikurangi padding atas/bawah — footer menempati zona padding
     bawah, jadi konten harus muat di area konten agar tidak menimpa
     footer), lalu cabut emulasi sebelum print().
     - Peluapan ringan s.d. sedang (rasio >= 0,55): section diperkecil
       proporsional dengan zoom agar pas satu halaman, rata tengah.
     - Peluapan besar (rasio < 0,55): section dibiarkan MENGALIR ALAMI ke
       halaman berikut TANPA zoom (tinggi auto, overflow visible);
       padding section di-clone Chrome pada tiap fragmen
       (box-decoration-break: clone pada CSS cetak) sehingga halaman
       lanjutan tetap bermargin atas/bawah, dan baris tabel tidak
       terbelah (tr break-inside avoid).
     Menggabungkan zoom dengan fragmentasi (versi sebelumnya) terbukti
     menghasilkan fragmen yang menempel terpotong di tepi atas halaman.
     Pengukuran pada layout layar biasa (flex) juga tidak dipakai karena
     tingginya berbeda dari layout cetak. */
  function sesuaikanSectionMelimpah(doc) {
    var el = null;
    try {
      var view = doc.defaultView || window;
      var bagianUk = ukuranPagePdf().split(" ");
      var wMm = (bagianUk.length === 2 && /mm$/.test(bagianUk[0])) ? parseFloat(bagianUk[0]) : 215.9;
      var hMm = (bagianUk.length === 2 && /mm$/.test(bagianUk[1])) ? parseFloat(bagianUk[1]) : 279.4;
      var mmPx = 96 / 25.4;
      var lebarPx = Math.round(wMm * mmPx);
      var tinggiPx = Math.round((hMm - 1) * mmPx);
      var prefiks = (doc === document) ? "#pdfArea " : "";
      var cssEmu =
        prefiks + ".docx-wrapper{display:block!important;padding:0!important;margin:0!important;width:" + lebarPx + "px!important}" +
        prefiks + "section.docx{display:block!important;position:relative!important;box-sizing:border-box!important;width:" + lebarPx + "px!important;height:" + tinggiPx + "px!important;min-height:0!important;padding-bottom:calc(3cm - 1mm)!important;overflow:visible!important;margin:0!important}" +
        prefiks + "section.docx>footer{position:absolute!important;left:0!important;right:0!important;bottom:1.2cm!important}" +
        prefiks + ".docx-wrapper table{table-layout:fixed!important;max-width:100%!important;margin-left:auto!important;margin-right:auto!important}" +
        prefiks + ".docx-wrapper td,.docx-wrapper th{overflow-wrap:break-word!important}" +
        prefiks + ".docx-wrapper tr{break-inside:avoid!important;page-break-inside:avoid!important}";
      el = doc.createElement("style");
      el.id = "pdfEmulasiCetak";
      el.textContent = cssEmu;
      (doc.head || doc.documentElement).appendChild(el);
      var secs = doc.querySelectorAll("section.docx");
      Array.prototype.forEach.call(secs, function (s) {
        if (sectionLandscape(s)) return;
        var cs = view.getComputedStyle(s);
        var padT = parseFloat(cs.paddingTop) || 0, padB = parseFloat(cs.paddingBottom) || 0;
        var availC = s.clientHeight - padT - padB;
        var needC = s.scrollHeight - padT - padB;
        if (!availC || needC <= availC + 2) return;
        var rasio = availC / needC;
        if (rasio >= 0.55) {
          s.style.zoom = rasio.toFixed(3);
          s.style.setProperty("margin-left", "auto", "important");
          s.style.setProperty("margin-right", "auto", "important");
        } else {
          s.style.setProperty("height", "auto", "important");
          s.style.setProperty("overflow", "visible", "important");
          s.style.setProperty("min-height", "0", "important");
        }
      });
    } catch (e) { /* abaikan: lanjut cetak apa adanya */ }
    try { if (el && el.parentNode) el.parentNode.removeChild(el); } catch (e) { /* abaikan */ }
  }

  async function buatPdf() {
    var status = $("status");
    var btnPdf = $("btnPdf");
    var btn = $("btnBuat");
    var dipilih = Array.prototype.map.call(document.querySelectorAll(".dev:checked"), function (c) { return c.value; });
    if (!dipilih.length) { status.innerHTML = '<span class="err">Centang dulu minimal 1 perangkat.</span>'; return; }
    var data = {};
    KOLOM_DATA.forEach(function (k) { data[k] = ($(k).value || "").trim(); });
    data.siswa = siswaState;
    if (!data.nama_sekolah || !data.nama_guru) {
      status.innerHTML = '<span class="err">Nama sekolah dan nama guru wajib diisi.</span>'; return;
    }
    if (!global.docx || !global.docx.renderAsync) {
      status.innerHTML = '<span class="err">Pustaka PDF (docx-preview) belum termuat. Periksa koneksi internet lalu muat ulang halaman.</span>'; return;
    }
    /* Jendela cetak dibuka SEKARANG, masih dalam gesture klik, agar tidak
       diblokir popup-blocker. Mencetak dari DOM off-screen halaman utama
       terbukti menghasilkan PDF kosong di Chrome (konten di luar viewport
       tidak ter-raster ke PDF), karena itu pencetakan dilakukan dari jendela
       khusus yang hanya berisi hasil render pada posisi normal. */
    var win = null;
    try { win = window.open("", "_blank"); } catch (e) { win = null; }
    try { localStorage.setItem("dataGuruWeb", JSON.stringify(data)); } catch (e) { /* abaikan */ }
    btn.disabled = true; btnPdf.disabled = true;
    try {
      status.textContent = "Menyiapkan gambar…";
      var imgs = {
        ttd_guru: await ambilGambar("ttd_guru"),
        ttd_kepala: await ambilGambar("ttd_kepala"),
        cap_sekolah: await ambilGambar("cap_sekolah")
      };
      if (win) {
        try {
          win.document.open();
          win.document.write("<!DOCTYPE html><html><head><meta charset=\"utf-8\"><title>Perangkat Pembelajaran</title></head><body style=\"font-family:system-ui,sans-serif;padding:24px\">Menyiapkan dokumen PDF…</body></html>");
          win.document.close();
        } catch (e) { win = null; }
      }
      var area = $("pdfArea");
      area.innerHTML = "";
      for (var i = 0; i < dipilih.length; i++) {
        status.textContent = "Merender PDF " + (i + 1) + "/" + dipilih.length + ": " + dipilih[i] + " …";
        var template = await ambilTemplate(dipilih[i]);
        var hasil = await buatDocxTerisi(template, data, imgs);
        /* PENTING: docx-preview mengosongkan styleContainer dan bodyContainer
           pada setiap render. Jangan pernah oper document.body sebagai
           styleContainer — seluruh isi halaman ikut terhapus dan #pdfArea
           tercabut dari dokumen (inilah penyebab PDF kosong sebelumnya).
           Setiap dokumen dirender ke wadah sendiri agar hasil render
           beberapa dokumen tidak saling menghapus. */
        var perakit = document.createElement("div");
        area.appendChild(perakit);
        await global.docx.renderAsync(hasil.slice().buffer, perakit, undefined, {
          inWrapper: true, ignoreWidth: false, ignoreHeight: false,
          breakPages: true, className: "docx", useBase64URL: true
        });
      }
      if (win && !win.closed) {
        status.innerHTML = '<span class="ok">Membuka dialog cetak di jendela baru — pilih “Simpan sebagai PDF” untuk menyimpan berkasnya.</span>';
        var htmlCetak = bangunHtmlCetak(area);
        win.document.open();
        win.document.write(htmlCetak);
        win.document.close();
        try {
          await Promise.race([
            (async function () {
              if (win.document.readyState !== "complete") {
                await new Promise(function (res) { win.addEventListener("load", res, { once: true }); });
              }
              var imgsWin = win.document.images;
              await Promise.all(Array.prototype.map.call(imgsWin, function (im) {
                return (im && im.decode) ? im.decode().catch(function () {}) : Promise.resolve();
              }));
              if (win.document.fonts && win.document.fonts.ready) await win.document.fonts.ready;
            })(),
            new Promise(function (r) { setTimeout(r, 4000); })
          ]);
        } catch (e) { /* lanjut saja */ }
        sesuaikanSectionMelimpah(win.document);
        await new Promise(function (r) { setTimeout(r, 200); });
        try { win.focus(); } catch (e) { /* abaikan */ }
        win.onafterprint = function () { bersihPdf(); try { win.close(); } catch (e) { /* abaikan */ } };
        try { win.print(); } catch (e) {
          status.innerHTML = '<span class="err">Gagal membuka dialog cetak: ' + (e && e.message ? e.message : e) + '</span>';
        }
      } else {
        /* Fallback (popup diblokir / jendela ditutup pengguna): tampilkan area
           render di layout normal halaman ini, lalu cetak dari halaman utama. */
        setUkuranPagePdf();
        judulAsliPdf = document.title;
        document.title = "Perangkat Pembelajaran";
        area.classList.add("pdf-tampil");
        sesuaikanSectionMelimpah(document);
        status.innerHTML = '<span class="ok">Jendela baru tidak tersedia — membuka dialog cetak dari halaman ini. Pilih “Simpan sebagai PDF”.</span>';
        setTimeout(function () { window.print(); }, 300);
      }
    } catch (e) {
      status.innerHTML = '<span class="err">Gagal membuat PDF: ' + (e && e.message ? e.message : e) + '</span>';
      bersihPdf();
      if (win && !win.closed) { try { win.close(); } catch (err) { /* abaikan */ } }
    } finally {
      btn.disabled = false; btnPdf.disabled = false;
    }
  }
  window.addEventListener("afterprint", bersihPdf);

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", pasangUI);
  else pasangUI();
})(typeof window !== "undefined" ? window : globalThis);
