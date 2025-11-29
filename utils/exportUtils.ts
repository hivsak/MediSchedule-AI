
import { DailySchedule, Doctor, ScheduleConfig } from '../types';
import { format } from 'date-fns';
import { th } from 'date-fns/locale';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import { 
  Document, 
  Packer, 
  Paragraph, 
  Table, 
  TableCell, 
  TableRow, 
  WidthType, 
  TextRun, 
  AlignmentType, 
  ShadingType, 
  PageOrientation, 
  BorderStyle, 
  VerticalAlign,
  TableLayoutType
} from 'docx';

const saveAs = (blob: Blob, name: string) => {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, 100);
};

const getDocName = (id: string | null, doctors: Doctor[]) => {
  if (!id) return '-';
  const doc = doctors.find(d => d.id === id);
  return doc ? doc.name : '-';
};

const getDocPhone = (id: string | null, doctors: Doctor[]) => {
  if (!id) return '';
  const doc = doctors.find(d => d.id === id);
  return doc ? `(${doc.phone})` : '';
};

// Helper to convert buffer to base64 for jsPDF
const arrayBufferToBase64 = (buffer: ArrayBuffer) => {
  let binary = '';
  const bytes = new Uint8Array(buffer);
  const len = bytes.byteLength;
  for (let i = 0; i < len; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return window.btoa(binary);
};

export const exportToPDF = async (schedule: DailySchedule[], doctors: Doctor[], config: ScheduleConfig) => {
  // A4 Portrait: 210mm x 297mm
  const doc = new jsPDF('p', 'mm', 'a4'); 
  
  const buddhistYear = config.year + 543;
  const monthName = format(new Date(config.year, config.month), 'MMMM', { locale: th });
  const fullTitle = `ตารางเวรแพทย์อายุรกรรม ประจำเดือน ${monthName} พ.ศ. ${buddhistYear}`;

  try {
    // 1. Fetch Thai Font (Sarabun) - Use Direct TTF Link from Google Fonts
    // WOFF files often fail with jsPDF. TTF is required.
    const fontUrl = "https://fonts.gstatic.com/s/sarabun/v13/DtVjJx26TKEr37c9aAFJn2QN.ttf";
    const fontRes = await fetch(fontUrl);
    if (!fontRes.ok) throw new Error("Failed to load font");
    const fontBuffer = await fontRes.arrayBuffer();
    const fontBase64 = arrayBufferToBase64(fontBuffer);

    // 2. Add Font to VFS
    doc.addFileToVFS("Sarabun-Regular.ttf", fontBase64);
    doc.addFont("Sarabun-Regular.ttf", "Sarabun", "normal");
    doc.setFont("Sarabun");
  } catch (e) {
    console.error("Font loading failed, falling back to standard font (Thai may not render)", e);
  }
  
  doc.setFontSize(16);
  doc.text(fullTitle, 105, 12, { align: 'center' }); // Centered title

  const tableData = schedule.map(day => {
    let dateStr = format(new Date(day.date), 'd MMM\n(EEE)', { locale: th });
    if (day.holidayName) {
      dateStr += `\n${day.holidayName}`;
    }
    
    // Structure: Date | Gen-Morn | Gen-Aft | Gen-Night | ICU-Morn | ICU-Aft | ICU-Night
    const row = [
      dateStr,
      // General Ward
      day.shifts.morning ? `${getDocName(day.shifts.morning.general, doctors)}\n${getDocPhone(day.shifts.morning.general, doctors)}` : '-',
      `${getDocName(day.shifts.afternoon.general, doctors)}\n${getDocPhone(day.shifts.afternoon.general, doctors)}`,
      `${getDocName(day.shifts.night.general, doctors)}\n${getDocPhone(day.shifts.night.general, doctors)}`,
      // ICU Ward
      day.shifts.morning ? `${getDocName(day.shifts.morning.icu, doctors)}\n${getDocPhone(day.shifts.morning.icu, doctors)}` : '-',
      `${getDocName(day.shifts.afternoon.icu, doctors)}\n${getDocPhone(day.shifts.afternoon.icu, doctors)}`,
      `${getDocName(day.shifts.night.icu, doctors)}\n${getDocPhone(day.shifts.night.icu, doctors)}`,
    ];
    return row;
  });

  // Calculate Column Widths for Portrait
  // A4 Width = 210mm. 
  // Margins = 7mm left + 7mm right = 14mm total.
  // Printable width = 196mm.
  // 7 Columns. 196 / 7 = 28mm exactly.
  const colWidth = 28;

  autoTable(doc, {
    head: [
      [
        { content: 'วันที่', rowSpan: 2, styles: { valign: 'middle', halign: 'center' } }, 
        { content: 'สามัญ / นอกแผนก / Stroke', colSpan: 3, styles: { halign: 'center', fillColor: [127, 149, 209] } }, // #7F95D1
        { content: 'ICU / CCU STEMI', colSpan: 3, styles: { halign: 'center', fillColor: [240, 114, 92] } } // #F0725C
      ],
      [
        'เช้า\n8.30-16.30', 'บ่าย\n16.30-0.30', 'ดึก\n0.30-8.30',
        'เช้า\n8.30-16.30', 'บ่าย\n16.30-0.30', 'ดึก\n0.30-8.30'
      ]
    ],
    body: tableData,
    startY: 16,
    margin: { left: 7, right: 7 }, // Tight margins for Portrait
    styles: { 
      fontSize: 10, // Adjusted to fit content better in single page
      font: 'Sarabun', 
      cellPadding: 1,
      valign: 'middle',
      halign: 'center',
      lineWidth: 0.1,
      overflow: 'linebreak'
    },
    headStyles: {
      fontSize: 11,
      fontStyle: 'bold',
      textColor: 255
    },
    // Enforce Equal Widths
    columnStyles: {
      0: { cellWidth: colWidth },
      1: { cellWidth: colWidth },
      2: { cellWidth: colWidth },
      3: { cellWidth: colWidth },
      4: { cellWidth: colWidth },
      5: { cellWidth: colWidth },
      6: { cellWidth: colWidth },
    },
    theme: 'grid',
    didParseCell: (data: any) => {
       if (data.section === 'body') {
         const day = schedule[data.row.index];
         if (day.isHoliday) {
            data.cell.styles.fillColor = [254, 242, 242]; // red-50
            data.cell.styles.textColor = [185, 28, 28]; // red-700
         }
       }
    }
  });

  doc.save(`medical_schedule_${buddhistYear}_${config.month + 1}.pdf`);
};

export const exportToDocx = async (schedule: DailySchedule[], doctors: Doctor[], config: ScheduleConfig) => {
  const buddhistYear = config.year + 543;
  const monthName = format(new Date(config.year, config.month), 'MMMM', { locale: th });
  const fullTitle = `ตารางเวรแพทย์อายุรกรรม ประจำเดือน ${monthName} พ.ศ. ${buddhistYear}`;
  
  const FONT_NAME = "TH SarabunPSK";
  // User requested ~14pt. 
  // 14pt = 28 half-points.
  const FONT_SIZE_PT = 14;
  const FONT_SIZE_HALF_PT = FONT_SIZE_PT * 2; 

  // Helper to create Header Cells with Borders and Centers
  const createHeaderCell = (text: string, color: string, colSpan: number = 1, rowSpan: number = 1) => new TableCell({
    children: [new Paragraph({ 
        children: [new TextRun({ 
            text, 
            bold: true, 
            color: "FFFFFF",
            font: FONT_NAME,
            size: FONT_SIZE_HALF_PT
        })],
        alignment: AlignmentType.CENTER,
    })],
    shading: { fill: color, type: ShadingType.CLEAR },
    columnSpan: colSpan,
    rowSpan: rowSpan,
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 40, bottom: 40, left: 40, right: 40 }
  });
  
  const createSubHeaderCell = (text: string) => new TableCell({
    children: [new Paragraph({ 
        children: [new TextRun({ 
            text, 
            bold: true,
            font: FONT_NAME,
            size: FONT_SIZE_HALF_PT
        })],
        alignment: AlignmentType.CENTER 
    })], 
    shading: { fill: "F3F4F6", type: ShadingType.CLEAR }, // Gray-100
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 40, bottom: 40, left: 40, right: 40 }
  });

  const tableRows = [
    // Main Header Row
    new TableRow({
      children: [
        createHeaderCell("วันที่", "1F2937", 1, 2), // Dark Gray
        createHeaderCell("สามัญ / นอกแผนก", "7F95D1", 3, 1), // Custom Blue #7F95D1
        createHeaderCell("ICU / CCU", "F0725C", 3, 1), // Custom Red #F0725C
      ],
    }),
    // Sub Header Row
    new TableRow({
      children: [
        createSubHeaderCell("เช้า"),
        createSubHeaderCell("บ่าย"),
        createSubHeaderCell("ดึก"),
        createSubHeaderCell("เช้า"),
        createSubHeaderCell("บ่าย"),
        createSubHeaderCell("ดึก"),
      ]
    })
  ];

  schedule.forEach(day => {
    let dateStr = format(new Date(day.date), 'd MMM', { locale: th }); // Short date for column space
    if (day.holidayName) {
      dateStr += `\n(${day.holidayName.substring(0, 10)}..)`; // Truncate holiday name if too long
    }
    const isHoliday = day.isHoliday;
    const color = isHoliday ? "FEF2F2" : "FFFFFF"; // Red-50 or White

    // Helper for doctor cell
    const createDocCell = (id: string | null) => {
       const doc = doctors.find(d => d.id === id);
       
       const paragraphs = [];
       if (!id || !doc) {
         paragraphs.push(new Paragraph({ 
             children: [new TextRun({ text: '-', font: FONT_NAME, size: FONT_SIZE_HALF_PT })],
             alignment: AlignmentType.CENTER
         }));
       } else {
         paragraphs.push(new Paragraph({ 
             children: [new TextRun({ text: doc.name, font: FONT_NAME, size: FONT_SIZE_HALF_PT })],
             alignment: AlignmentType.CENTER
         }));
         // Add phone in smaller text
         if (doc.phone) {
            paragraphs.push(new Paragraph({ 
                children: [new TextRun({ text: `(${doc.phone})`, font: FONT_NAME, size: FONT_SIZE_HALF_PT - 4, color: "666666" })],
                alignment: AlignmentType.CENTER
            }));
         }
       }

       return new TableCell({
         children: paragraphs,
         shading: { fill: color, type: ShadingType.CLEAR },
         verticalAlign: VerticalAlign.CENTER,
         margins: { top: 40, bottom: 40, left: 40, right: 40 }
       });
    };

    // Date Cell
    const dateCell = new TableCell({
      children: [new Paragraph({ 
          children: [new TextRun({ text: dateStr, font: FONT_NAME, size: FONT_SIZE_HALF_PT, bold: isHoliday })],
          alignment: AlignmentType.CENTER 
      })],
      shading: { fill: color, type: ShadingType.CLEAR },
      verticalAlign: VerticalAlign.CENTER,
      margins: { top: 40, bottom: 40, left: 40, right: 40 }
    });

    tableRows.push(
      new TableRow({
        children: [
          dateCell,
          // General
          createDocCell(day.shifts.morning?.general || null),
          createDocCell(day.shifts.afternoon.general),
          createDocCell(day.shifts.night.general),
          // ICU
          createDocCell(day.shifts.morning?.icu || null),
          createDocCell(day.shifts.afternoon.icu),
          createDocCell(day.shifts.night.icu),
        ]
      })
    );
  });

  // Calculate total width for A4 Portrait with Narrow Margins (0.5 inch / 1.27 cm)
  // Page Width: 11906 DXA
  // Left/Right Margin: 720 DXA each -> 1440 DXA total.
  // Content Width: 10466 DXA.
  // 7 Columns -> 1495 DXA per column.
  const COL_WIDTH = 1495;

  const doc = new Document({
    sections: [{
      properties: {
        page: {
           size: {
             orientation: PageOrientation.PORTRAIT // Portrait
           },
           margin: {
             top: 720, // 0.5 inch (Narrow)
             bottom: 720,
             left: 720,
             right: 720
           }
        }
      },
      children: [
        new Paragraph({
          children: [new TextRun({ 
            text: fullTitle,
            font: FONT_NAME,
            size: 36, // 18pt
            bold: true
          })],
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 }
        }),
        new Table({
          layout: TableLayoutType.FIXED, // FORCE EQUAL WIDTHS
          rows: tableRows,
          width: { size: 100, type: WidthType.PERCENTAGE },
          columnWidths: [COL_WIDTH, COL_WIDTH, COL_WIDTH, COL_WIDTH, COL_WIDTH, COL_WIDTH, COL_WIDTH],
          borders: {
             top: { style: BorderStyle.SINGLE, size: 4, color: "888888" },
             bottom: { style: BorderStyle.SINGLE, size: 4, color: "888888" },
             left: { style: BorderStyle.SINGLE, size: 4, color: "888888" },
             right: { style: BorderStyle.SINGLE, size: 4, color: "888888" },
             insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" },
             insideVertical: { style: BorderStyle.SINGLE, size: 4, color: "DDDDDD" },
          }
        }),
      ],
    }],
  });

  const blob = await Packer.toBlob(doc);
  saveAs(blob, `medical_schedule_${buddhistYear}_${config.month + 1}.docx`);
};
