import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import ExcelJS from 'exceljs';
import PptxGenJS from 'pptxgenjs';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import type { DocKind } from '../types/document';

export async function createNewDocxBytes(sample = false): Promise<Uint8Array> {
  const children = sample
    ? [
        new Paragraph({
          text: 'AllPick Office 회의록 샘플',
          heading: HeadingLevel.HEADING_1,
        }),
        new Paragraph({
          children: [
            new TextRun({ text: '작성일: ', bold: true }),
            new TextRun({ text: new Date().toLocaleDateString('ko-KR') }),
          ],
        }),
        new Paragraph({
          children: [
            new TextRun({
              text: '이 문서는 앱에서 직접 열고, 텍스트·서식·표를 수정한 뒤 다시 ',
            }),
            new TextRun({ text: '.docx 오피스 파일', bold: true, color: '1D4ED8' }),
            new TextRun({ text: '로 저장할 수 있는 샘플 문서입니다.' }),
          ],
        }),
        new Paragraph({
          text: '주요 안건',
          heading: HeadingLevel.HEADING_2,
        }),
        new Paragraph({
          text: '모바일 Word, Excel, PowerPoint 편집 기능 점검',
          bullet: { level: 0 },
        }),
        new Paragraph({
          text: '오프라인 PDF 뷰어 및 검색 기능 확인',
          bullet: { level: 0 },
        }),
        new Paragraph({
          text: 'Google Play 스토어 출시 준비',
          bullet: { level: 0 },
        }),
        new Paragraph({
          text: '일정 요약표',
          heading: HeadingLevel.HEADING_2,
        }),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            new TableRow({
              children: ['단계', '내용', '상태'].map(
                (label) =>
                  new TableCell({
                    shading: { fill: 'E2E8F0', type: ShadingType.CLEAR, color: 'auto' },
                    borders: {
                      top: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                      bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                      left: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                      right: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                    },
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: label, bold: true })],
                      }),
                    ],
                  }),
              ),
            }),
            ...[
              ['1단계', 'Word / Excel / PPT 기본 편집기 구현', '진행 중'],
              ['2단계', 'PDF 뷰어 및 모바일 UI 최적화', '진행 중'],
              ['3단계', 'Android APK/AAB 빌드 및 테스트', '예정'],
            ].map(
              (row) =>
                new TableRow({
                  children: row.map(
                    (cellText) =>
                      new TableCell({
                        borders: {
                          top: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                          bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                          left: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                          right: { style: BorderStyle.SINGLE, size: 1, color: 'CBD5E1' },
                        },
                        children: [new Paragraph({ text: cellText })],
                      }),
                  ),
                }),
            ),
          ],
        }),
      ]
    : [
        new Paragraph({
          text: '새 문서',
          heading: HeadingLevel.HEADING_1,
        }),
        new Paragraph({
          text: '여기에 내용을 입력하세요.',
        }),
      ];

  const doc = new Document({
    sections: [{ properties: {}, children }],
  });

  const blob = await Packer.toBlob(doc);
  return new Uint8Array(await blob.arrayBuffer());
}

export async function createNewXlsxBytes(sample = false): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'AllPick Office';
  wb.created = new Date();

  const sheet = wb.addWorksheet(sample ? '지출내역' : 'Sheet1');
  if (sample) {
    sheet.columns = [
      { header: '항목', key: 'item', width: 22 },
      { header: '수량', key: 'qty', width: 10 },
      { header: '단가(원)', key: 'price', width: 14 },
      { header: '합계(원)', key: 'total', width: 16 },
    ];
    const headerRow = sheet.getRow(1);
    headerRow.eachCell((cell) => {
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E40AF' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    });

    sheet.addRow({ item: '노트북 거치대', qty: 2, price: 32000, total: { formula: 'B2*C2', result: 64000 } });
    sheet.addRow({ item: '무선 키보드', qty: 1, price: 68000, total: { formula: 'B3*C3', result: 68000 } });
    sheet.addRow({ item: 'USB-C 허브', qty: 3, price: 24000, total: { formula: 'B4*C4', result: 72000 } });
    sheet.addRow({ item: '총 합계', qty: { formula: 'SUM(B2:B4)', result: 6 }, price: '', total: { formula: 'SUM(D2:D4)', result: 204000 } });
    sheet.getRow(5).eachCell((cell) => {
      cell.font = { bold: true };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    });

    const sheet2 = wb.addWorksheet('메모');
    sheet2.getCell('A1').value = '시트 추가/수정 후 다시 .xlsx로 저장할 수 있습니다.';
    sheet2.getCell('A1').font = { bold: true, color: { argb: 'FF047857' } };
  } else {
    sheet.getCell('A1').value = '항목';
    sheet.getCell('B1').value = '값';
    sheet.getRow(1).eachCell((cell) => {
      cell.font = { bold: true };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    });
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

export async function createNewPptxBytes(sample = false): Promise<Uint8Array> {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9';
  pptx.author = 'AllPick Office';

  const slide1 = pptx.addSlide();
  slide1.background = { color: 'F8FAFC' };
  slide1.addText(sample ? 'AllPick Office 프레젠테이션' : '새 프레젠테이션', {
    x: 0.7,
    y: 1.5,
    w: 8.6,
    h: 1.1,
    fontSize: 32,
    bold: true,
    color: '0F172A',
    align: 'center',
  });
  slide1.addText(
    sample
      ? '텍스트 상자를 탭해서 바로 수정하고, 다시 .pptx로 저장해 보세요!'
      : '부제목을 입력하세요',
    {
      x: 1.0,
      y: 2.8,
      w: 8.0,
      h: 0.9,
      fontSize: 18,
      color: '475569',
      align: 'center',
    },
  );

  if (sample) {
    const slide2 = pptx.addSlide();
    slide2.background = { color: 'FFFFFF' };
    slide2.addText('주요 기능 요약', {
      x: 0.6,
      y: 0.45,
      w: 8.8,
      h: 0.7,
      fontSize: 26,
      bold: true,
      color: '1E40AF',
    });
    slide2.addText(
      '• 기존 PPTX 파일의 텍스트 직접 수정\n• 새 텍스트 상자 및 이미지 추가\n• 슬라이드 추가 · 복제 · 삭제\n• 원본 테마를 유지하며 .pptx로 다시 저장',
      {
        x: 0.8,
        y: 1.4,
        w: 8.4,
        h: 3.4,
        fontSize: 18,
        color: '334155',
      },
    );
  }

  const output = await pptx.write({ outputType: 'uint8array' });
  return output as Uint8Array;
}

export async function createSamplePdfBytes(): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.create();
  const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const bodyFont = await pdfDoc.embedFont(StandardFonts.Helvetica);

  const page1 = pdfDoc.addPage([595.28, 841.89]);
  page1.drawRectangle({
    x: 0,
    y: 740,
    width: 595.28,
    height: 102,
    color: rgb(0.118, 0.251, 0.686),
  });
  page1.drawText('AllPick Office — Sample PDF Document', {
    x: 44,
    y: 790,
    size: 22,
    font: boldFont,
    color: rgb(1, 1, 1),
  });
  page1.drawText('Offline Mobile PDF Viewer & Office Editor', {
    x: 44,
    y: 762,
    size: 12,
    font: bodyFont,
    color: rgb(0.85, 0.91, 1),
  });

  const lines = [
    'Welcome to AllPick Office!',
    '',
    'Supported Formats:',
    '1. Microsoft Word (.docx) - Open, edit rich text & tables, save back as .docx',
    '2. Microsoft Excel (.xlsx) - Multi-sheet editing, formulas, styling, save as .xlsx',
    '3. Microsoft PowerPoint (.pptx) - Edit slide texts, add text/images/slides, save as .pptx',
    '4. Adobe PDF (.pdf) - High-DPI crisp offline rendering, zoom, page jump, text search',
    '',
    'Try using the zoom buttons or search bar above to search for "Excel" or "Office"!',
  ];
  let y = 690;
  for (const line of lines) {
    page1.drawText(line, {
      x: 44,
      y,
      size: line.startsWith('Welcome') ? 16 : 12,
      font: line.startsWith('Welcome') || line.startsWith('Supported') ? boldFont : bodyFont,
      color: rgb(0.12, 0.16, 0.23),
    });
    y -= 24;
  }

  const page2 = pdfDoc.addPage([595.28, 841.89]);
  page2.drawText('Page 2 — Multi-page PDF Navigation Test', {
    x: 44,
    y: 780,
    size: 18,
    font: boldFont,
    color: rgb(0.118, 0.251, 0.686),
  });
  page2.drawText(
    'This second page verifies smooth scrolling, page counters, and cross-page text search.',
    {
      x: 44,
      y: 740,
      size: 12,
      font: bodyFont,
      color: rgb(0.2, 0.25, 0.33),
    },
  );

  return await pdfDoc.save();
}

export async function createBlankDocument(kind: Exclude<DocKind, 'pdf'>): Promise<Uint8Array> {
  if (kind === 'docx') return createNewDocxBytes(false);
  if (kind === 'xlsx') return createNewXlsxBytes(false);
  return createNewPptxBytes(false);
}
