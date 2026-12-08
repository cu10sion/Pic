import ExcelJS from 'exceljs';

const SAMPLE_PICS: Array<{ name: string; count: number }> = [
  { name: 'Ahmad Faiz', count: 124 }, // Akan dipecah: 50 + 50 + 24 (3 fail)
  { name: 'Siti Nurhaliza', count: 78 }, // Akan dipecah: 50 + 28 (2 fail)
  { name: 'Muhammad Hafiz', count: 50 }, // Tepat 50 (1 fail)
  { name: 'Nurul Aisyah', count: 34 }, // Kurang 50 (1 fail)
  { name: 'Tan Wei Ming', count: 19 }, // Kurang 50 (1 fail)
  { name: 'Priya Nair', count: 62 }, // Akan dipecah: 50 + 12 (2 fail)
];

const NEGERI_LIST = ['Selangor', 'Johor', 'Pulau Pinang', 'Perak', 'Sabah', 'Sarawak', 'Kedah', 'Pahang'];
const KATEGORI_LIST = ['Permohonan Baru', 'Pembaharuan', 'Semakan Teknikal', 'Kelulusan Khas'];
const STATUS_LIST = ['Dalam Proses', 'Menunggu Dokumen', 'Disahkan', 'Tindakan Susulan'];

const BANDAR_SEKSYEN_LIST = [
  'Bandar Butterworth Seksyen 5',
  'Bandar George Town Seksyen 11W',
  'Bandar Bukit Mertajam Seksyen',
  'Mukim 12',
  'Bandar Kulim Seksyen 3',
  'Mukim Sungai Petani',
];

export async function createSampleWorkbookFile(): Promise<File> {
  const headers = [
    'No. Rujukan',        // A
    'Tarikh Daftar',      // B
    'Kod Cawangan',       // C
    'Negeri',             // D
    'Daerah',             // E
    'Nama Pemohon',       // F
    'No. Kad Pengenalan', // G
    'Telefon',            // H
    'Emel',               // I
    'Kategori',           // J
    'Jenis Permohonan',   // K
    'Sub-Unit',           // L
    'No. Lot',            // M
    'Bandar / Mukim',     // N
    'Seksyen',            // O
    'Tarikh Sasaran',     // P
    'Status Semasa',      // Q
    'Catatan Awal',       // R
    'Nama PIC',           // S (Column S)
    'Penyelia',           // T
    'Tarikh Kemaskini',   // U
    'Rujukan Dalaman',    // V
  ];

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Senarai_Rekod', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  ws.columns = headers.map((h, idx) => ({
    key: `col_${idx}`,
    width: idx === 13 ? 30 : Math.max(14, h.length + 5),
  }));

  const headerRow = ws.addRow(headers);
  headerRow.height = 26;
  headerRow.eachCell((cell, colNumber) => {
    cell.font = {
      name: 'Calibri',
      size: 11,
      bold: true,
      color: { argb: 'FFFFFFFF' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: colNumber === 19 ? 'FF0F766E' : 'FF1E293B' },
    };
    cell.alignment = {
      vertical: 'middle',
      horizontal: 'center',
      wrapText: true,
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });

  const expandedPicPool: string[] = [];
  for (const item of SAMPLE_PICS) {
    for (let i = 0; i < item.count; i++) {
      expandedPicPool.push(item.name);
    }
  }

  for (let i = expandedPicPool.length - 1; i > 0; i--) {
    const j = (i * 37 + 13) % (i + 1);
    [expandedPicPool[i], expandedPicPool[j]] = [expandedPicPool[j], expandedPicPool[i]];
  }

  let seq = 1;
  for (const pic of expandedPicPool) {
    const negeri = NEGERI_LIST[seq % NEGERI_LIST.length];
    const kategori = KATEGORI_LIST[seq % KATEGORI_LIST.length];
    const status = STATUS_LIST[seq % STATUS_LIST.length];
    const regDate = new Date(Date.UTC(2026, seq % 11, (seq % 27) + 1));
    const targetDate = new Date(Date.UTC(2026, (seq + 1) % 11, (seq % 26) + 2));
    const updateDate = new Date(Date.UTC(2026, 11, (seq % 20) + 1));
    const noLot = String(5440 + seq).padStart(7, '0');
    const bandarMukim = BANDAR_SEKSYEN_LIST[seq % BANDAR_SEKSYEN_LIST.length];

    const row = ws.addRow([
      `REF-2026-${String(seq).padStart(4, '0')}`,
      regDate,
      `CW-${String((seq % 14) + 1).padStart(2, '0')}`,
      negeri,
      `Daerah ${(seq % 6) + 1}`,
      `Pemohon #${seq}`,
      `9001${String((seq % 89) + 10)}-10-${String(1000 + seq).slice(-4)}`,
      `01${(seq % 8) + 2}-${String(1000000 + seq * 31).slice(0, 7)}`,
      `pemohon${seq}@contoh.my`,
      kategori,
      seq % 2 === 0 ? 'Atas Talian' : 'Kaunter',
      `Unit ${String.fromCharCode(65 + (seq % 4))}`,
      noLot,
      bandarMukim,
      '',
      targetDate,
      status,
      seq % 4 === 0 ? 'Perlu pengesahan lanjut' : '-',
      pic,
      seq % 2 === 0 ? 'En. Razak' : 'Pn. Faridah',
      updateDate,
      `INT-${String(seq).padStart(5, '0')}`,
    ]);

    row.height = 20;
    row.eachCell((cell, colNumber) => {
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };
      cell.alignment = { vertical: 'middle', horizontal: 'left' };

      if (colNumber === 2 || colNumber === 16 || colNumber === 21) {
        cell.numFmt = 'dd/mm/yyyy';
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else if (colNumber === 13) {
        cell.numFmt = '@';
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else if (colNumber === 15) {
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else if (colNumber === 19) {
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F766E' } };
      }
    });

    seq++;
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new File([buffer], 'Data_Rekod_Contoh_2026.xlsx', {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}
