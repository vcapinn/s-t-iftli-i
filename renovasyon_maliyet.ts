function main(workbook: ExcelScript.Workbook) {
  let sheet = workbook.getActiveWorksheet();

  // ==========================================
  // 1. GÖRSEL AYARLAR (Sütun Genişlikleri)
  // ==========================================
  sheet.getRange("A:A").getFormat().setColumnWidth(280);
  sheet.getRange("B:B").getFormat().setColumnWidth(80);
  sheet.getRange("C:C").getFormat().setColumnWidth(80);
  sheet.getRange("D:E").getFormat().setColumnWidth(130);

  // ==========================================
  // 2. ŞABLON VE GİRDİ ALANLARINI OLUŞTUR
  // ==========================================
  sheet.getRange("A1:B1").merge();
  sheet.getRange("A1").setValue("1. BANYO BİLGİLERİ");
  sheet.getRange("A1").getFormat().getFill().setColor("4F81BD");
  sheet.getRange("A1").getFormat().getFont().setColor("FFFFFF");
  sheet.getRange("A1").getFormat().getFont().setBold(true);

  let banyoSorular = [
    { metin: "Banyo Kırım ve Hafriyat (1=Evet, 0=Hayır)", def: 1 },
    { metin: "Banyo Tesisat Yenileme (1=Evet, 0=Hayır)", def: 1 },
    { metin: "Banyo Zemin Seramiği (m2)", def: 6 },
    { metin: "Banyo Duvar Seramiği (m2)", def: 22 },
    { metin: "Klozet ve Lavabo Seti (Adet)", def: 1 },
    { metin: "Duş Teknesi / Küvet (Adet)", def: 1 },
    { metin: "Batarya ve Duş Seti (Adet)", def: 1 },
    { metin: "Ayna ve Aksesuar Seti (Adet)", def: 1 }
  ];
  yazSorular(sheet, 2, banyoSorular);

  sheet.getRange("A11:B11").merge();
  sheet.getRange("A11").setValue("2. MUTFAK BİLGİLERİ");
  sheet.getRange("A11").getFormat().getFill().setColor("E36C09");
  sheet.getRange("A11").getFormat().getFont().setColor("FFFFFF");
  sheet.getRange("A11").getFormat().getFont().setBold(true);

  let mutfakSorular = [
    { metin: "Mutfak Kırım ve Hafriyat (1=Evet, 0=Hayır)", def: 1 },
    { metin: "Mutfak Tesisat Yenileme (1=Evet, 0=Hayır)", def: 1 },
    { metin: "Mutfak Zemin Seramiği (m2)", def: 12 },
    { metin: "Tezgah Arası Desenli Seramik (m2)", def: 4 },
    { metin: "Mutfak Dolabı ve Tezgah (mtül)", def: 6 },
    { metin: "Evye + Batarya Seti (Adet)", def: 1 },
    { metin: "Ankastre Set (Ocak, Fırın, Davlumbaz) (Adet)", def: 1 }
  ];
  yazSorular(sheet, 12, mutfakSorular);

  sheet.getRange("A20:B20").merge();
  sheet.getRange("A20").setValue("3. GENEL / DİĞER ODALAR / TESİSAT");
  sheet.getRange("A20").getFormat().getFill().setColor("77933C");
  sheet.getRange("A20").getFormat().getFont().setColor("FFFFFF");
  sheet.getRange("A20").getFormat().getFont().setBold(true);

  let genelSorular = [
    { metin: "Laminat Parke Toplam Alan (m2)", def: 80 },
    { metin: "Boya Yapılacak Toplam Alan (m2)", def: 150 },
    { metin: "Asma Tavan Yapılacak Alan (m2)", def: 15 },
    { metin: "Priz, Anahtar, Kablo Paketi (Oda Sayısı)", def: 5 },
    { metin: "Sigorta Kutusu / Dağıtım Panosu (Adet)", def: 1 },
    { metin: "Armatür / Aydınlatma (Adet)", def: 8 },
    { metin: "İç Kapılar (Kasa+Kanat+Pervaz) (Adet)", def: 6 },
    { metin: "Pencere Değişimi/Revizyonu (m2)", def: 0 },
    { metin: "Zemin Eşik ve Pervazları (mt)", def: 10 },
    { metin: "Kombi veya Klima (Adet)", def: 1 },
    { metin: "Radyatör / Petek (Adet)", def: 5 },
    { metin: "Silikon, Köpük, Vida vb. Sarf Malzeme (Set)", def: 1 },
    { metin: "İskele / Ekipman Kirası (Gün)", def: 0 }
  ];
  yazSorular(sheet, 21, genelSorular);

  // ==========================================
  // 3. VERİLERİ OKU VE HESAPLA
  // ==========================================
  const fiyatlar: { [key: string]: number } = {
    "Kırım Ekibi (Oda Başı)": 3000,
    "Sıhhi/Elektrik Tesisat Altyapısı (Oda)": 8000,
    "Düz Seramik (m2)": 450,
    "Desenli Seramik (m2)": 750,
    "Kalekim (Torba)": 180,
    "Derz Dolgu (Paket)": 90,
    "Klozet ve Lavabo Seti": 8500,
    "Duş Teknesi ve Kabin": 9000,
    "Batarya ve Duş Seti": 4500,
    "Ayna ve Banyo Aksesuarları": 2500,
    "Mutfak Dolabı ve Tezgah (mt)": 12000,
    "Evye ve Eviye Bataryası": 6000,
    "Ankastre Set": 18000,
    "Parke (m2)": 450,
    "Parke Şiltesi + Süpürgelik (Paket m2)": 90,
    "Boya ve Astar (m2)": 150,
    "Asma Tavan Malzemesi (m2)": 350,
    "Elektrik: Priz/Anahtar/Kablo Paketi": 2500,
    "Elektrik: Sigorta Kutusu ve Pano": 3500,
    "Elektrik: Armatür ve Aydınlatma": 1200,
    "Doğrama: İç Kapı Seti": 7500,
    "Doğrama: Pencere Revizyonu (m2)": 4000,
    "Doğrama: Zemin Eşik Profilleri (mt)": 200,
    "Isıtma: Kombi veya Klima Cihazı": 35000,
    "Isıtma: Radyatör / Petek": 4000,
    "Genel: Sarf Malzemeler (Silikon/Köpük vb.)": 2500,
    "Genel: İskele ve Ekipman Kirası (Gün)": 1500,
    "Nakliye ve Hafriyat Kamyonu": 3500,
    "Tesisat Ustası (Gün)": 2500,
    "Seramik Ustası (Gün)": 3000,
    "Parke Ustası (Gün)": 2200,
    "Boya Ustası (Gün)": 2000,
    "Alçıpan/Tavan Ustası (Gün)": 2800,
    "Mobilya Montaj Ustası (Gün)": 2500
  };

  let bKirim = Number(sheet.getRange("B2").getValue()) || 0;
  let bTesisat = Number(sheet.getRange("B3").getValue()) || 0;
  let bZeminSeramik = Number(sheet.getRange("B4").getValue()) || 0;
  let bDuvarSeramik = Number(sheet.getRange("B5").getValue()) || 0;
  let bKlozet = Number(sheet.getRange("B6").getValue()) || 0;
  let bDus = Number(sheet.getRange("B7").getValue()) || 0;
  let bBatarya = Number(sheet.getRange("B8").getValue()) || 0;
  let bAksesuar = Number(sheet.getRange("B9").getValue()) || 0;

  let mKirim = Number(sheet.getRange("B12").getValue()) || 0;
  let mTesisat = Number(sheet.getRange("B13").getValue()) || 0;
  let mZeminSeramik = Number(sheet.getRange("B14").getValue()) || 0;
  let mTezgahArasi = Number(sheet.getRange("B15").getValue()) || 0;
  let mDolap = Number(sheet.getRange("B16").getValue()) || 0;
  let mEvye = Number(sheet.getRange("B17").getValue()) || 0;
  let mAnkastre = Number(sheet.getRange("B18").getValue()) || 0;

  let gParke = Number(sheet.getRange("B21").getValue()) || 0;
  let gBoya = Number(sheet.getRange("B22").getValue()) || 0;
  let gTavan = Number(sheet.getRange("B23").getValue()) || 0;
  let gElektrikPaket = Number(sheet.getRange("B24").getValue()) || 0;
  let gSigorta = Number(sheet.getRange("B25").getValue()) || 0;
  let gArmatur = Number(sheet.getRange("B26").getValue()) || 0;
  let gKapi = Number(sheet.getRange("B27").getValue()) || 0;
  let gPencere = Number(sheet.getRange("B28").getValue()) || 0;
  let gEsik = Number(sheet.getRange("B29").getValue()) || 0;
  let gKombi = Number(sheet.getRange("B30").getValue()) || 0;
  let gPetek = Number(sheet.getRange("B31").getValue()) || 0;
  let gSarf = Number(sheet.getRange("B32").getValue()) || 0;
  let gIskele = Number(sheet.getRange("B33").getValue()) || 0;

  let rapor: { mahal: string, kalem: string, miktar: number, fiyat: number }[] = [];

  // BANYO
  if (bKirim > 0) rapor.push(yarat("BANYO", "Kırım Ekibi (Oda Başı)", bKirim, fiyatlar));
  if (bTesisat > 0) {
    rapor.push(yarat("BANYO", "Sıhhi/Elektrik Tesisat Altyapısı (Oda)", bTesisat, fiyatlar));
    rapor.push(yarat("BANYO", "Tesisat Ustası (Gün)", 2, fiyatlar));
  }
  let bTopSer = bZeminSeramik + bDuvarSeramik;
  if (bTopSer > 0) {
    rapor.push(yarat("BANYO", "Düz Seramik (m2)", bTopSer * 1.05, fiyatlar));
    rapor.push(yarat("BANYO", "Kalekim (Torba)", bTopSer / 4, fiyatlar));
    rapor.push(yarat("BANYO", "Derz Dolgu (Paket)", bTopSer / 10, fiyatlar));
    rapor.push(yarat("BANYO", "Seramik Ustası (Gün)", bTopSer / 15, fiyatlar));
  }
  if (bKlozet > 0) rapor.push(yarat("BANYO", "Klozet ve Lavabo Seti", bKlozet, fiyatlar));
  if (bDus > 0) rapor.push(yarat("BANYO", "Duş Teknesi ve Kabin", bDus, fiyatlar));
  if (bBatarya > 0) rapor.push(yarat("BANYO", "Batarya ve Duş Seti", bBatarya, fiyatlar));
  if (bAksesuar > 0) rapor.push(yarat("BANYO", "Ayna ve Banyo Aksesuarları", bAksesuar, fiyatlar));

  // MUTFAK
  if (mKirim > 0) rapor.push(yarat("MUTFAK", "Kırım Ekibi (Oda Başı)", mKirim, fiyatlar));
  if (mTesisat > 0) {
    rapor.push(yarat("MUTFAK", "Sıhhi/Elektrik Tesisat Altyapısı (Oda)", mTesisat, fiyatlar));
    rapor.push(yarat("MUTFAK", "Tesisat Ustası (Gün)", 1.5, fiyatlar));
  }
  if (mZeminSeramik > 0) {
    rapor.push(yarat("MUTFAK", "Düz Seramik (m2)", mZeminSeramik * 1.05, fiyatlar));
    rapor.push(yarat("MUTFAK", "Kalekim (Torba)", mZeminSeramik / 4, fiyatlar));
    rapor.push(yarat("MUTFAK", "Seramik Ustası (Gün)", mZeminSeramik / 15, fiyatlar));
  }
  if (mTezgahArasi > 0) {
    rapor.push(yarat("MUTFAK", "Desenli Seramik (m2)", mTezgahArasi * 1.15, fiyatlar));
    rapor.push(yarat("MUTFAK", "Derz Dolgu (Paket)", mTezgahArasi / 10, fiyatlar));
    rapor.push(yarat("MUTFAK", "Seramik Ustası (Gün)", mTezgahArasi / 10, fiyatlar));
  }
  if (mDolap > 0) {
    rapor.push(yarat("MUTFAK", "Mutfak Dolabı ve Tezgah (mt)", mDolap, fiyatlar));
    rapor.push(yarat("MUTFAK", "Mobilya Montaj Ustası (Gün)", mDolap / 5, fiyatlar));
  }
  if (mEvye > 0) rapor.push(yarat("MUTFAK", "Evye ve Eviye Bataryası", mEvye, fiyatlar));
  if (mAnkastre > 0) rapor.push(yarat("MUTFAK", "Ankastre Set", mAnkastre, fiyatlar));

  // GENEL VE DİĞER
  if (gParke > 0) {
    rapor.push(yarat("GENEL", "Parke (m2)", gParke * 1.05, fiyatlar));
    rapor.push(yarat("GENEL", "Parke Şiltesi + Süpürgelik (Paket m2)", gParke, fiyatlar));
    rapor.push(yarat("GENEL", "Parke Ustası (Gün)", gParke / 30, fiyatlar));
  }
  if (gBoya > 0) {
    rapor.push(yarat("GENEL", "Boya ve Astar (m2)", gBoya, fiyatlar));
    rapor.push(yarat("GENEL", "Boya Ustası (Gün)", gBoya / 40, fiyatlar));
  }
  if (gTavan > 0) {
    rapor.push(yarat("GENEL", "Asma Tavan Malzemesi (m2)", gTavan * 1.10, fiyatlar));
    rapor.push(yarat("GENEL", "Alçıpan/Tavan Ustası (Gün)", gTavan / 10, fiyatlar));
  }
  if (gElektrikPaket > 0) rapor.push(yarat("ELEKTRİK", "Elektrik: Priz/Anahtar/Kablo Paketi", gElektrikPaket, fiyatlar));
  if (gSigorta > 0) rapor.push(yarat("ELEKTRİK", "Elektrik: Sigorta Kutusu ve Pano", gSigorta, fiyatlar));
  if (gArmatur > 0) rapor.push(yarat("ELEKTRİK", "Elektrik: Armatür ve Aydınlatma", gArmatur, fiyatlar));

  if (gKapi > 0) rapor.push(yarat("DOĞRAMA", "Doğrama: İç Kapı Seti", gKapi, fiyatlar));
  if (gPencere > 0) rapor.push(yarat("DOĞRAMA", "Doğrama: Pencere Revizyonu (m2)", gPencere, fiyatlar));
  if (gEsik > 0) rapor.push(yarat("DOĞRAMA", "Doğrama: Zemin Eşik Profilleri (mt)", gEsik, fiyatlar));

  if (gKombi > 0) rapor.push(yarat("ISITMA", "Isıtma: Kombi veya Klima Cihazı", gKombi, fiyatlar));
  if (gPetek > 0) rapor.push(yarat("ISITMA", "Isıtma: Radyatör / Petek", gPetek, fiyatlar));

  if (gSarf > 0) rapor.push(yarat("GENEL", "Genel: Sarf Malzemeler (Silikon/Köpük vb.)", gSarf, fiyatlar));
  if (gIskele > 0) rapor.push(yarat("GENEL", "Genel: İskele ve Ekipman Kirası (Gün)", gIskele, fiyatlar));

  rapor.push(yarat("GENEL", "Nakliye ve Hafriyat Kamyonu", 1, fiyatlar));

  // ==========================================
  // 4. RAPORU TABLOYA YAZDIRMA
  // ==========================================
  let oldTable = workbook.getTable("MaliyetTablosu");
  if (oldTable) { oldTable.delete(); }

  let baslikSatiri = 36;
  sheet.getRange(`A${baslikSatiri}:E150`).clear();

  let headers = [["MAHAL", "KALEM", "MİKTAR", "FİYAT", "TOPLAM"]];
  sheet.getRange(`A${baslikSatiri}:E${baslikSatiri}`).setValues(headers);

  let dataRows: (string | number)[][] = [];
  for (let i = 0; i < rapor.length; i++) {
    dataRows.push([rapor[i].mahal, rapor[i].kalem, rapor[i].miktar, rapor[i].fiyat, ""]);
  }

  if (dataRows.length > 0) {
    let sonSatir = baslikSatiri + dataRows.length;
    let dataRangeStr = `A${baslikSatiri + 1}:E${sonSatir}`;
    sheet.getRange(dataRangeStr).setValues(dataRows);

    let tableRangeStr = `A${baslikSatiri}:E${sonSatir}`;
    let newTable = workbook.addTable(sheet.getRange(tableRangeStr), true);
    newTable.setName("MaliyetTablosu");
    newTable.setPredefinedTableStyle("TableStyleLight9");

    newTable.getColumnByName("TOPLAM").getRangeBetweenHeaderAndTotal().setFormula("=[@MİKTAR]*[@FİYAT]");

    sheet.getRange(`D${baslikSatiri + 1}:E${sonSatir}`).setNumberFormat("#,##0 ₺");
  }

  // ==========================================
  // 5. FİNAL ÖZETİ
  // ==========================================
  let summaryRow = baslikSatiri + dataRows.length + 3;

  sheet.getRange(`D${summaryRow}`).setValue("MÜŞTERİ TEKLİFİ (Risk+Kâr Dahil):");
  sheet.getRange(`E${summaryRow}`).setFormula(`=SUM(MaliyetTablosu[TOPLAM])*1.45`);

  let ozetAlani = sheet.getRange(`D${summaryRow}:E${summaryRow}`);
  ozetAlani.getFormat().getFont().setBold(true);
  ozetAlani.getFormat().getFont().setSize(12);
  ozetAlani.getFormat().getFill().setColor("FFC000");
  ozetAlani.setNumberFormat("#,##0 ₺");
}

// YARDIMCI FONKSİYONLAR
function yazSorular(sheet: ExcelScript.Worksheet, startRow: number, sorular: { metin: string, def: number }[]) {
  for (let i = 0; i < sorular.length; i++) {
    let cellA = sheet.getRange("A" + (startRow + i));
    let cellB = sheet.getRange("B" + (startRow + i));

    cellA.setValue(sorular[i].metin);

    // Düzeltme: getEdgeBottom() yerine getItem(BorderIndex.edgeBottom) kullanılıyor
    cellA.getFormat().getBorders().getItem(ExcelScript.BorderIndex.edgeBottom).setWeight(ExcelScript.BorderWeight.thin);
    cellA.getFormat().getBorders().getItem(ExcelScript.BorderIndex.edgeBottom).setColor("#E0E0E0");
    cellB.getFormat().getBorders().getItem(ExcelScript.BorderIndex.edgeBottom).setWeight(ExcelScript.BorderWeight.thin);
    cellB.getFormat().getBorders().getItem(ExcelScript.BorderIndex.edgeBottom).setColor("#E0E0E0");

    cellB.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    if (cellB.getValue() === "") {
      cellB.setValue(sorular[i].def);
    }
  }
}

function yarat(mahal: string, kalem: string, miktar: number, fiyatlar: { [key: string]: number }) {
  return { mahal: mahal, kalem: kalem, miktar: Math.ceil(miktar), fiyat: fiyatlar[kalem] || 0 };
}
