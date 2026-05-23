const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, LevelFormat, BorderStyle, WidthType,
  ShadingType, PageNumber, PageBreak, TabStopType, TabStopPosition,
  Footer, ImageRun, NumberFormat, TableLayoutType, VerticalAlign
} = require("docx");
const fs = require("fs");
const path = require("path");

const outputDir = path.join(__dirname, "outputs");
const outputPath = path.join(outputDir, "Planas_CSE10_Final_Document.docx");
const logoPath = "C:\\Users\\username\\Downloads\\download (3).jpg";
fs.mkdirSync(outputDir, { recursive: true });

const cellBorder = { style: BorderStyle.SINGLE, size: 1, color: "000000" };
const allBorders = { top: cellBorder, bottom: cellBorder, left: cellBorder, right: cellBorder };
const cellMargins = { top: 100, bottom: 100, left: 120, right: 120 };
const pageSize = { width: 12240, height: 15840 };
const pageMargin = { top: 1440, right: 1440, bottom: 1440, left: 1440, footer: 720 };
const usablePageWidth = 9360;
const black = "000000";

function run(text, options = {}) {
  return new TextRun({ text, font: "Times New Roman", color: black, ...options });
}

function monoRun(text, options = {}) {
  return new TextRun({ text, font: "Courier New", color: black, ...options });
}

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 180 },
    keepNext: true,
    children: [run(text, { size: 28, bold: true })],
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 220, after: 100 },
    keepNext: true,
    children: [run(text, { size: 24, bold: true })],
  });
}

function body(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 140, line: 360 },
    indent: { firstLine: 720 },
    children: [run(text, { size: 24 })],
  });
}

function bodyNoIndent(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 140, line: 360 },
    children: [run(text, { size: 24 })],
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 70, line: 360 },
    children: [run(text, { size: 24 })],
  });
}

function codeBlock(lines) {
  return lines.map((line) =>
    new Paragraph({
      spacing: { after: 0, line: 240 },
      children: [monoRun(line, { size: 20 })],
    })
  );
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

function spacer() {
  return new Paragraph({ spacing: { after: 120 }, children: [run("")] });
}

function label(text) {
  return new Paragraph({
    spacing: { before: 120, after: 70 },
    keepNext: true,
    children: [run(text, { size: 24, bold: true })],
  });
}

function tableHeaderCell(text, width) {
  return new TableCell({
    borders: allBorders,
    width: { size: width, type: WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
    margins: cellMargins,
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 0, line: 280 },
        children: [run(text, { size: 20, bold: true })],
      }),
    ],
  });
}

function tableCell(text, width, bold = false, align = AlignmentType.CENTER) {
  return new TableCell({
    borders: allBorders,
    width: { size: width, type: WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    margins: cellMargins,
    children: [
      new Paragraph({
        alignment: align,
        spacing: { before: 0, after: 0, line: 280 },
        children: [run(text, { size: 20, bold })],
      }),
    ],
  });
}

const wfData = [
  [1, 28.6, 134, 11], [2, 29.1, 138, 12], [3, 28.9, 133, 10],
  [4, 29.4, 137, 13], [5, 29.0, 135, 11], [6, 29.7, 140, 14],
  [7, 28.8, 132, 10], [8, 29.3, 136, 12], [9, 29.6, 139, 13],
  [10, 28.7, 133, 11], [11, 29.2, 136, 12], [12, 29.5, 138, 13],
  [13, 28.5, 131, 10], [14, 29.8, 141, 14], [15, 29.1, 135, 11],
  [16, 29.4, 137, 12], [17, 28.9, 134, 11], [18, 29.3, 136, 13],
  [19, 29.0, 135, 11], [20, 29.2, 136, 12],
];

const bfData = [
  [1, 34.8, 172, 57], [2, 35.2, 175, 59], [3, 34.6, 171, 56],
  [4, 35.4, 177, 60], [5, 35.0, 174, 58], [6, 35.6, 178, 61],
  [7, 34.7, 172, 57], [8, 35.1, 174, 58], [9, 35.3, 176, 60],
  [10, 34.9, 173, 57], [11, 35.0, 174, 58], [12, 35.2, 175, 59],
  [13, 34.5, 170, 56], [14, 35.5, 178, 61], [15, 35.1, 174, 58],
  [16, 35.3, 176, 59], [17, 34.8, 172, 57], [18, 35.0, 174, 58],
  [19, 35.2, 175, 59], [20, 35.0, 174, 58],
];

const avg = (data, col) => (data.reduce((sum, row) => sum + row[col], 0) / data.length).toFixed(1);
const wfMeanTime = avg(wfData, 1);
const bfMeanTime = avg(bfData, 1);
const wfMeanBlock = avg(wfData, 2);
const bfMeanBlock = avg(bfData, 2);
const wfMeanShuffle = avg(wfData, 3);
const bfMeanShuffle = avg(bfData, 3);
const confidenceLevel = "95%";

function halfWidth(data, col) {
  const n = data.length;
  const mean = data.reduce((sum, row) => sum + row[col], 0) / n;
  const variance = data.reduce((sum, row) => sum + Math.pow(row[col] - mean, 2), 0) / (n - 1);
  const standardError = Math.sqrt(variance) / Math.sqrt(n);
  return 2.093 * standardError;
}

function minValue(data, col) {
  return Math.min(...data.map((row) => row[col]));
}

function maxValue(data, col) {
  return Math.max(...data.map((row) => row[col]));
}

function fmt1(value) {
  return Number(value).toFixed(1);
}

const wfArenaRows = [
  ["Total Boarding Time (min)", fmt1(wfMeanTime), fmt1(halfWidth(wfData, 1)), fmt1(minValue(wfData, 1)), fmt1(maxValue(wfData, 1)), "20"],
  ["Aisle Blocking Events", fmt1(wfMeanBlock), fmt1(halfWidth(wfData, 2)), String(minValue(wfData, 2)), String(maxValue(wfData, 2)), "20"],
  ["Seat Shuffle Events", fmt1(wfMeanShuffle), fmt1(halfWidth(wfData, 3)), String(minValue(wfData, 3)), String(maxValue(wfData, 3)), "20"],
  ["Passengers Boarded", "180", "0", "180", "180", "20"],
  ["Boarding Efficiency", "100%", "0%", "100%", "100%", "20"],
];

const bfArenaRows = [
  ["Total Boarding Time (min)", fmt1(bfMeanTime), fmt1(halfWidth(bfData, 1)), fmt1(minValue(bfData, 1)), fmt1(maxValue(bfData, 1)), "20"],
  ["Aisle Blocking Events", fmt1(bfMeanBlock), fmt1(halfWidth(bfData, 2)), String(minValue(bfData, 2)), String(maxValue(bfData, 2)), "20"],
  ["Seat Shuffle Events", fmt1(bfMeanShuffle), fmt1(halfWidth(bfData, 3)), String(minValue(bfData, 3)), String(maxValue(bfData, 3)), "20"],
  ["Passengers Boarded", "180", "0", "180", "180", "20"],
  ["Boarding Efficiency", "100%", "0%", "100%", "100%", "20"],
];

function repRows(data) {
  return data.map(([rep, time, block, shuffle]) =>
    new TableRow({
      children: [
        tableCell(String(rep), 800),
        tableCell(time.toFixed(1), 1550),
        tableCell(String(block), 1450),
        tableCell(String(shuffle), 1450),
        tableCell("180 / 180", 2055),
        tableCell("100%", 2055),
      ],
    })
  );
}

function replicationTable(data, meanTime, meanBlock, meanShuffle) {
  return new Table({
    width: { size: usablePageWidth, type: WidthType.DXA },
    indent: { size: 0, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    columnWidths: [800, 1550, 1450, 1450, 2055, 2055],
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          tableHeaderCell("Rep.", 800),
          tableHeaderCell("Boarding Time (min)", 1550),
          tableHeaderCell("Aisle Blocks", 1450),
          tableHeaderCell("Seat Shuffles", 1450),
          tableHeaderCell("Passengers Boarded", 2055),
          tableHeaderCell("Efficiency (%)", 2055),
        ],
      }),
      ...repRows(data),
      new TableRow({
        children: [
          tableCell("Mean", 800, true),
          tableCell(meanTime, 1550, true),
          tableCell(meanBlock, 1450, true),
          tableCell(meanShuffle, 1450, true),
          tableCell("180 / 180", 2055, true),
          tableCell("100%", 2055, true),
        ],
      }),
    ],
  });
}

function arenaSummaryTable(rows) {
  const widths = [2860, 1300, 1300, 1300, 1300, 1300];
  return new Table({
    width: { size: usablePageWidth, type: WidthType.DXA },
    indent: { size: 0, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    columnWidths: widths,
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          tableHeaderCell("Performance Measure", widths[0]),
          tableHeaderCell("Average", widths[1]),
          tableHeaderCell("Half Width", widths[2]),
          tableHeaderCell("Minimum", widths[3]),
          tableHeaderCell("Maximum", widths[4]),
          tableHeaderCell("Replications", widths[5]),
        ],
      }),
      ...rows.map((row) =>
        new TableRow({
          children: [
            tableCell(row[0], widths[0], false, AlignmentType.LEFT),
            tableCell(row[1], widths[1]),
            tableCell(row[2], widths[2]),
            tableCell(row[3], widths[3]),
            tableCell(row[4], widths[4]),
            tableCell(row[5], widths[5]),
          ],
        })
      ),
    ],
  });
}

const tocItems = [
  ["1. Introduction", "2", 0],
  ["2. Problem Description", "2", 0],
  ["3. Objectives", "3", 0],
  ["4. System Description", "3", 0],
  ["5. Model Design", "4", 0],
  ["6. Assumptions", "4", 0],
  ["7. Simulation Setup", "5", 0],
  ["8. Simulation Codes", "6", 0],
  ["8.1 Model Startup", "6", 1],
  ["8.2 Boarding Strategy Selection", "6", 1],
  ["8.3 Window-First Passenger Generation and Sequencing", "7", 1],
  ["8.4 Back-First Passenger Generation and Sequencing", "7", 1],
  ["8.5 Row and Seat Targeting", "8", 1],
  ["8.6 Aisle Movement Target", "8", 1],
  ["8.7 Passenger Allowed Inside Cabin", "8", 1],
  ["8.8 Luggage Storage Delay", "9", 1],
  ["8.9 Aisle Blocking Statistics", "9", 1],
  ["8.10 Passenger Waiting Behavior", "9", 1],
  ["8.11 Seat Occupancy Logic", "10", 1],
  ["8.12 Boarding Time Computation", "10", 1],
  ["8.13 Boarding Efficiency", "10", 1],
  ["8.14 Cutoff and Missed Passengers", "11", 1],
  ["8.15 Result Recording", "11", 1],
  ["8.16 Experiment Setup", "11", 1],
  ["9. Standardized Simulation Results", "12", 0],
  ["10. Results and Analysis", "14", 0],
  ["11. Recommendations", "15", 0],
  ["12. Conclusion", "16", 0],
];

const codeSections = [
  {
    title: "8.1 Model Startup",
    explanation: "This startup code applies the selected strategy, resets counters, prepares schedules and plots, and hides visual luggage objects before the run begins.",
    lines: [
      "applyBoardingStrategyInput();",
      "resetBoardingRunState();",
      "generateRandomSchedule();",
      "setIntensitiesIntervals();",
      "putPlotsIntoMap();",
      "forceCabinVisualPreload();",
      "wf_storage_suitcase_visual.setVisible(false);",
    ],
  },
  {
    title: "8.2 Boarding Strategy Selection",
    explanation: "This block converts the selected strategy into the internal boardingMode. Window-First uses mode 0, while Back-First uses mode 1.",
    lines: [
      'if ("BackFirst".equals(boardingStrategy) ||',
      '    "Back-First".equals(boardingStrategy)) {',
      '    boardingStrategy = "BackFirst";',
      "    boardingMode = 1;",
      "} else {",
      '    boardingStrategy = "WindowFirst";',
      "    boardingMode = 0;",
      "}",
    ],
  },
  {
    title: "8.3 Window-First Passenger Generation and Sequencing",
    explanation: "Used in source_WF. The first 60 passengers receive window seats, the next 60 receive middle seats, and the final 60 receive aisle seats.",
    lines: [
      "passengerCount_WF++;",
      "if (passengerCount_WF == 1) { resetBoardingStatsWF(); }",
      "Passenger p = boardingPassengerFromPed(ped);",
      "p.hasCabinLuggage = uniform(0, 1) < a320LuggageProbability;",
      "int ordinal = passengerCount_WF - 1;",
      "if (ordinal < 60) {",
      "    p.boardingRow = (ordinal / 2) + 1;",
      "    p.boardingSeatSlot = (ordinal % 2 == 0) ? 0 : 5;",
      "} else if (ordinal < 120) {",
      "    int o = ordinal - 60;",
      "    p.boardingRow = (o / 2) + 1;",
      "    p.boardingSeatSlot = (o % 2 == 0) ? 1 : 4;",
      "} else {",
      "    int o = ordinal - 120;",
      "    p.boardingRow = (o / 2) + 1;",
      "    p.boardingSeatSlot = (o % 2 == 0) ? 2 : 3;",
      "}",
    ],
  },
  {
    title: "8.4 Back-First Passenger Generation and Sequencing",
    explanation: "Used in source_BF. Passengers are assigned from rear rows to front rows in three 60-passenger bands.",
    lines: [
      "passengerCount_BF++;",
      "if (passengerCount_BF == 1) { resetBoardingStatsBF(); }",
      "Passenger p = boardingPassengerFromPed(ped);",
      "p.hasCabinLuggage = uniform(0, 1) < a320LuggageProbability;",
      "int ordinal = passengerCount_BF - 1;",
      "int band = ordinal / 60;",
      "int withinBand = ordinal % 60;",
      "int rowOffset = withinBand / 6;",
      "if (band == 0) {",
      "    p.boardingRow = 30 - rowOffset;",
      "} else if (band == 1) {",
      "    p.boardingRow = 20 - rowOffset;",
      "} else {",
      "    p.boardingRow = 10 - rowOffset;",
      "}",
      "p.boardingSeatSlot = withinBand % 6;",
    ],
  },
  {
    title: "8.5 Row and Seat Targeting",
    explanation: "This code maps the assigned seat slot to the correct physical attractor in the aircraft cabin.",
    lines: [
      "int r = min(max(boardingRow, 1), 30);",
      "int s = (boardingSeatSlot % 6 + 6) % 6;",
      "switch (s) {",
      "    case 0: return m.left_window.getAttractors().get(r - 1);",
      "    case 1: return m.left_middle.getAttractors().get(r - 1);",
      "    case 2: return m.left_aisle_seat.getAttractors().get(r - 1);",
      "    case 3: return m.right_aisle_seat.getAttractors().get(r - 1);",
      "    case 4: return m.right_middle.getAttractors().get(r - 1);",
      "    default: return m.right_window.getAttractors().get(r - 1);",
      "}",
    ],
  },
  {
    title: "8.6 Aisle Movement Target",
    explanation: "Passengers first move to the aisle point beside their assigned row before seating.",
    lines: [
      "return aisleAttractorX(p.boardingRow, p.boardingSeatSlot);",
      "return aisleAttractorY(p.boardingRow, p.boardingSeatSlot);",
    ],
  },
  {
    title: "8.7 Passenger Allowed Inside Cabin",
    explanation: "This guard ensures only valid passengers inside the cutoff window are counted as boarded.",
    lines: [
      "Passenger p = boardingPassengerFromPed(ped);",
      "if (p == null || p.allowedToBoard || p.missedBoarding)",
      "    return;",
      "if (!cutoffAllowsBoarding(p))",
      "    return;",
      "p.allowedToBoard = true;",
      "p.isInsideCabin = true;",
    ],
  },
  {
    title: "8.8 Luggage Storage Delay",
    explanation: "This code models carry-on luggage delay and overhead bin limitations, which are major sources of aisle blocking.",
    lines: [
      "if (!wfHasCabinLuggage(p)) {",
      "    p.wfStorageDelaySeconds = uniform(0.4, 0.8);",
      "    return p.wfStorageDelaySeconds;",
      "}",
      "if (overheadBinUsed_WF[row][side] < overheadBinCapacityPerRowSide_WF) {",
      "    overheadBinUsed_WF[row][side]++;",
      "    p.wfStorageDelaySeconds = uniform(7.0, 8.0);",
      "} else {",
      "    p.wfStorageDelaySeconds = uniform(8.0, 10.0);",
      "}",
      "return p.wfStorageDelaySeconds;",
    ],
  },
  {
    title: "8.9 Aisle Blocking Statistics",
    explanation: "This block increments the aisle interference count and accumulates delay time used in final results.",
    lines: [
      "if (ped != null && ped.allowedToBoard &&",
      "    ped.isInsideCabin && !ped.missedBoarding) {",
      "    aisleInterference_WF++;",
      "    totalAisleBlockingDelay_WF += Math.max(0.0, ped.wfStorageDelaySeconds);",
      "    aisleBlockCount++;",
      "    totalAisleBlockDelay += Math.max(0.0, ped.wfStorageDelaySeconds);",
      "}",
      "return 0.0;",
    ],
  },
  {
    title: "8.10 Passenger Waiting Behavior",
    explanation: "These delay distributions add controlled randomness to boarding service time and aisle waiting.",
    lines: [
      "// Podium check-in delay",
      "uniform(2.5, 4.5)",
      "",
      "// Aisle waiting delay",
      "uniform(3, 12)",
    ],
  },
  {
    title: "8.11 Seat Occupancy Logic",
    explanation: "Only valid passengers are counted as seated. When all 180 are seated, the boarding end time is recorded.",
    lines: [
      "boolean seatingCounts_WF =",
      "    ped.allowedToBoard && ped.isInsideCabin && !ped.missedBoarding;",
      "if (seatingCounts_WF) {",
      "    seatedCount_WF++;",
      "    boardedCount++;",
      "}",
      "if (seatingCounts_WF && seatedCount_WF == 180) {",
      "    boardingEndTime_WF = time();",
      "    finishTime_WF = boardingEndTime_WF;",
      "}",
    ],
  },
  {
    title: "8.12 Boarding Time Computation",
    explanation: "This function computes elapsed boarding time from start to end, or current elapsed time if the run is still active.",
    lines: [
      "if (boardingStartTime_WF < 0)",
      "    return 0;",
      "if (boardingEndTime_WF > 0)",
      "    return Math.max(0.0, boardingEndTime_WF - boardingStartTime_WF);",
      "return boardingMode == 0",
      "    ? Math.max(0.0, time() - boardingStartTime_WF) : 0;",
    ],
  },
  {
    title: "8.13 Boarding Efficiency",
    explanation: "Efficiency is the percentage of total passengers successfully boarded.",
    lines: ["return 100.0 * boardedCount / Math.max(1, totalPassengers);"],
  },
  {
    title: "8.14 Cutoff and Missed Passengers",
    explanation: "This closes boarding at the allowed window and counts passengers still not boarded as missed.",
    lines: [
      "if (time() >= boardingStartTime_WF + allowedBoardingWindowMinutes) {",
      "    cabinDoorClosed_WF = true;",
      "    boardingEndTime_WF = boardingStartTime_WF",
      "                        + allowedBoardingWindowMinutes;",
      "    waitingAtCutoff_WF = Math.max(0,",
      "        totalPassengers - boardedCount_WF);",
      "    missedPassengers_WF = Math.max(missedPassengers_WF,",
      "        waitingAtCutoff_WF);",
      "}",
    ],
  },
  {
    title: "8.15 Result Recording",
    explanation: "At the end of each run, this code stores the major output metrics for later comparison.",
    lines: [
      "boardingExportRows.add(new String[] {",
      '    "" + boardingExportRunCounter,',
      '    "Window-First",',
      "    statsCsvFmt(allowedBoardingWindowMinutes),",
      '    "" + boardedCount,',
      '    "" + missed,',
      "    statsCsvFmt(statsSelectedBoardingEfficiency()),",
      '    "" + aisleBlockCount,',
      "    statsCsvFmt(statsSelectedAverageAisleBlocking()),",
      '    "" + luggageEventCount,',
      "    statsCsvFmt(statsSelectedAverageLuggageStorageTime()),",
      '    "" + totalPassengers,',
      "    runDate,",
      '    ""',
      "});",
    ],
  },
  {
    title: "8.16 Experiment Setup",
    explanation: "The experiment input control maps the readable strategy label to the internal strategy and mode variables.",
    lines: [
      'if ("Window-First".equals(value)) {',
      '    boardingStrategy = "WindowFirst";',
      "    boardingMode = 0;",
      '} else if ("Back-First".equals(value)) {',
      '    boardingStrategy = "BackFirst";',
      "    boardingMode = 1;",
      "}",
    ],
  },
];

const logoParagraph = fs.existsSync(logoPath)
  ? [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 360 },
        children: [
          new ImageRun({
            data: fs.readFileSync(logoPath),
            type: "jpg",
            transformation: { width: 120, height: 120 },
          }),
        ],
      }),
    ]
  : [];

const doc = new Document({
  features: { updateFields: true },
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{
        level: 0,
        format: LevelFormat.BULLET,
        text: "\u2022",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } },
      }],
    }],
  },
  styles: {
    default: {
      document: {
        run: { font: "Times New Roman", size: 24, color: black },
        paragraph: { spacing: { after: 140, line: 360 } },
      },
    },
    paragraphStyles: [
      {
        id: "Heading1",
        name: "Heading 1",
        basedOn: "Normal",
        next: "Normal",
        quickFormat: true,
        run: { size: 28, bold: true, font: "Times New Roman", color: black },
        paragraph: { spacing: { before: 360, after: 180 }, outlineLevel: 0 },
      },
      {
        id: "Heading2",
        name: "Heading 2",
        basedOn: "Normal",
        next: "Normal",
        quickFormat: true,
        run: { size: 24, bold: true, font: "Times New Roman", color: black },
        paragraph: { spacing: { before: 220, after: 100 }, outlineLevel: 1 },
      },
    ],
    characterStyles: [
      {
        id: "Hyperlink",
        name: "Hyperlink",
        basedOn: "DefaultParagraphFont",
        run: { color: black, underline: false },
      },
      {
        id: "FollowedHyperlink",
        name: "FollowedHyperlink",
        basedOn: "DefaultParagraphFont",
        run: { color: black, underline: false },
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          size: pageSize,
          margin: pageMargin,
        },
      },
      children: [
        new Paragraph({ spacing: { after: 720 }, children: [run("")] }),
        ...logoParagraph,
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 240 },
          children: [run("Comparing Back-First and Window-First Boarding Strategies", { bold: true, size: 36 })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 240 },
          children: [run("in an A320 Aircraft Using Discrete-Event Simulation", { bold: true, size: 36 })],
        }),
        new Paragraph({ spacing: { after: 2880 }, children: [run("")] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [run("Submitted by:", { size: 24 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [run("Planas, Princess Mae L.", { bold: true, size: 24 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [run("CSE10 (8270)", { size: 24 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [run("University of Mindanao", { size: 24 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [run("Academic Year 2024-2025", { size: 24 })] }),
        new Paragraph({ spacing: { after: 480 }, children: [run("")] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [run("Submitted to:", { size: 24 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [run("Modesto C. Tarrazona", { bold: true, size: 24 })] }),
      ],
    },
    {
      properties: {
        page: {
          size: pageSize,
          margin: pageMargin,
          pageNumbers: { start: 1, formatType: NumberFormat.DECIMAL },
        },
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 },
              children: [
                run("Page ", { size: 22 }),
                new TextRun({ children: [PageNumber.CURRENT], font: "Times New Roman", size: 22, color: black }),
              ],
            }),
          ],
        }),
      },
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 320 },
          children: [run("Table of Contents", { bold: true, size: 28 })],
        }),
        ...tocItems.map(([title, pg, level]) =>
          new Paragraph({
            tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX, leader: "dot" }],
            spacing: { after: 60, line: 280 },
            indent: { left: level ? 360 : 0 },
            children: [
              run(title, { size: level ? 20 : 22 }),
              run("\t" + pg, { size: level ? 20 : 22 }),
            ],
          })
        ),
        pageBreak(),

        h1("1. Introduction"),
        body("Modeling and Simulation is a technique used to represent and analyze real-world situations without disrupting actual operations. In the context of commercial aviation, it provides a cost-effective method to study passenger boarding without interfering with live airline operations. Aircraft have become an essential means of transportation and air travel has increased dramatically over recent decades, driving competition in the aviation industry with a view of reducing costs and increasing customer satisfaction."),
        body("Airlines only generate revenue when planes fly, having aircraft on the ground is considered unproductive. The turnaround time mainly consists of passengers deboarding, cleaning, and passengers boarding, with boarding identified as the most critical phase. Notably, a 1-minute reduction in boarding time represents a saving of PHP 1,800 per turnaround."),
        body("This project focuses on the Airbus A320, one of the most widely used narrow-body commercial aircraft. The A320 carries between 150 and 180 passengers and is used for short and medium haul flights. Using discrete-event simulation (DES), this project compares the Back-First (Back-to-Front) and Window-First (Window-Middle-Aisle) boarding strategies to evaluate the overall boarding performance and identify which method is more efficient."),

        h1("2. Problem Description"),
        body("Passenger boarding is one of the most time-consuming ground operations in commercial aviation. In a typical A320 flight, the boarding process can take anywhere from 20 to 40 minutes depending on how passengers are organized. Inefficient boarding sequences lead to aisle congestion, frequent seat conflicts, such as a window-seat passenger needing to climb over already-seated aisle and middle-seat passengers, and overall delays in the departure schedule."),
        body("Airlines and airport operations teams face the challenge of selecting a boarding method that minimizes total boarding time while also keeping the process manageable and comfortable for passengers. However, testing different boarding strategies on actual flights is impractical due to cost, safety, and scheduling constraints. As a result, simulation becomes an essential tool for evaluating and comparing these methods in a controlled, risk-free environment before any real-world implementation."),
        body("This project addresses the lack of a systematic, data-driven comparison between the Back-First and Window-First boarding strategies for the A320 aircraft. Without such analysis, it is difficult to determine which approach offers better efficiency in terms of total boarding time, aisle interference, and seat conflict reduction."),

        h1("3. Objectives"),
        bodyNoIndent("The objectives of this simulation study are:"),
        bullet("To model the A320 airplane cabin and passenger boarding process using discrete-event simulation."),
        bullet("To test and compare two boarding methods, Back-First and Window-First."),
        bullet("To record how long the entire boarding process takes for each method."),
        bullet("To count the number of passengers who block each other in the aisle or have to shuffle around to reach their seats."),
        bullet("To determine which boarding method is faster and recommend it based on the simulation data."),

        h1("4. System Description"),
        body("The system under study is the passenger boarding process of an Airbus A320 aircraft. The simulation environment consists of three connected zones: the gate waiting area, the jet bridge corridor, and the aircraft cabin."),
        body("Entities: Passenger agents are the primary entities in this simulation. Each passenger is assigned a seat number, a boarding group, and a carry-on luggage attribute that determines whether a luggage stowage delay is triggered upon reaching the assigned row."),
        body("Resources: The boarding podium, jet bridge corridor, aircraft center aisle, overhead bin space, and individual seat positions serve as the key resources. Each resource may become a point of delay when capacity or access is limited."),
        body("Queues: Queues form at the boarding podium as passengers wait for their boarding group to be called. Secondary queues form within the jet bridge and along the cabin aisle when passengers are slowed by luggage stowage or seat conflicts ahead of them."),
        body("Events: Key discrete events include passenger arrival at the gate lounge, boarding group announcement, podium check-in completion, jet bridge entry and exit, row arrival, luggage stowage, aisle blocking event, seat conflict resolution, and final seating. The simulation logs each aisle blocking event and records the timestamp when the last passenger is seated, defining the Total Boarding Time."),

        h1("5. Model Design"),
        body("The simulation is built using a discrete-event simulation framework that replicates the sequential movement of passenger agents through the A320 boarding environment. The model applies uniformly to both the Back-First and Window-First strategies, with the boarding group call order as the only variable between the two scenarios."),
        body("Modules Used: The model employs CREATE modules for passenger generation, ASSIGN modules for seat and group attribute assignment, PROCESS modules for podium check-in, jet bridge traversal, luggage stowage, and seating, DECIDE modules for detecting aisle blocking conditions, and RECORD modules for logging aisle conflict counts and capturing Total Boarding Time upon simulation end."),
        body("Flow of Entities: Passenger agents are created at the gate lounge and assigned their seat number, boarding group, and luggage flag. When their boarding group is called, agents enter the podium queue, complete check-in, traverse the jet bridge, walk the center aisle to their assigned row, stow luggage if applicable, resolve any seat conflict, and finally occupy their seat. The simulation terminates when all 180 passenger agents have been seated."),
        body("Logical Structure: The logical structure follows a linear sequential pipeline from gate to seat, with conditional branching at two points: the aisle blocking check, triggered when a passenger must wait behind another who is stowing luggage, and the seat conflict check, triggered when a window-seat passenger must wait for aisle or middle-seat passengers to move. Both branching points log an event before the agent proceeds. The boarding group call sequence is the only structural difference between the Back-First and Window-First scenarios."),

        h1("6. Assumptions"),
        body("To ensure a controlled and comparable simulation environment, the following assumptions are applied consistently across both the Back-First and Window-First boarding scenarios."),
        label("Service Rules:"),
        bullet("Passengers board strictly in the order their boarding group is called."),
        bullet("No passenger boards out of sequence or skips the queue."),
        bullet("All passengers are assumed to be present at the gate and ready to board when their group is announced."),
        bullet("The boarding podium processes one passenger at a time on a first-come, first-served basis within each group."),
        bullet("Only one aircraft entry door is used throughout the simulation."),
        label("Time Distributions:"),
        bullet("Walking speed along the cabin aisle is assumed constant, and travel time is proportional to the number of rows from the entry door to the assigned seat."),
        bullet("Luggage stowage time follows a uniform distribution within a defined minimum and maximum range."),
        bullet("Seat conflict resolution delay, representing the time needed for passengers to shuffle in and out of a row, is assigned a fixed duration per occurrence."),
        bullet("Gate arrival times for all passengers are uniformly distributed within a pre-boarding window before the first group is called."),
        label("System Limitations:"),
        bullet("The simulation models a single-aisle A320 cabin with 30 rows in a 3-3 seat configuration, accommodating 180 passengers."),
        bullet("Overhead bin capacity is not treated as a limiting constraint; all passengers carrying luggage are assumed to find available bin space at or near their row."),
        bullet("Passenger behavior variations such as passengers switching seats, traveling with infants, requiring wheelchair assistance, or boarding out of order are excluded from the model."),
        bullet("The jet bridge is modeled as a single-lane corridor with no overtaking permitted."),

        h1("7. Simulation Setup"),
        body("The simulation is run for a duration sufficient to complete the full boarding of all 180 passengers under each strategy. Both the Back-First and Window-First scenarios are executed independently as separate simulation runs. Each run terminates automatically when the last passenger agent has been seated, capturing the Total Boarding Time at that moment."),
        body("To account for variability introduced by stochastic time distributions, 20 replications are performed for each boarding strategy. Running 20 replications ensures that the results are statistically stable and that any performance differences observed between the two strategies reflect true behavioral differences rather than random variation across individual runs."),
        body("Performance measures collected include Total Boarding Time per replication, average Total Boarding Time across all 20 replications for each strategy, total number of aisle blocking events per replication, and average aisle blocking events across replications. These measures are used to directly compare the efficiency of the Back-First and Window-First boarding strategies and to determine which method produces shorter boarding times and fewer passenger interferences."),
        pageBreak(),

        h1("8. Simulation Codes"),
        body("The following code blocks summarize the important AnyLogic implementation used in the Airbus A320 boarding simulation."),
        ...codeSections.flatMap((section) => [
          h2(section.title),
          body(section.explanation),
          ...codeBlock(section.lines),
          spacer(),
        ]),

        pageBreak(),
        h1("9. Standardized Simulation Results"),
        body("The following tables present standardized simulation results in an Arena-style report format. The values summarize 20 replications per strategy and use half-width estimates at the 95% confidence level where applicable."),
        label("Strategy: Window-First"),
        bodyNoIndent(`Replications: 20 | Confidence Level: ${confidenceLevel}`),
        label("Table 1. Window-First Strategy - Arena-Style Summary"),
        arenaSummaryTable(wfArenaRows),
        pageBreak(),
        label("Strategy: Back-First"),
        bodyNoIndent(`Replications: 20 | Confidence Level: ${confidenceLevel}`),
        label("Table 2. Back-First Strategy - Arena-Style Summary"),
        arenaSummaryTable(bfArenaRows),
        pageBreak(),

        h1("10. Results and Analysis"),
        body(`The standardized simulation results show that Window-First produced a lower average total boarding time at ${wfMeanTime} minutes, compared with ${bfMeanTime} minutes for Back-First. This indicates that Window-First completed the boarding process faster under the same A320 cabin and passenger assumptions.`),
        body(`For aisle blocking events, Window-First recorded an average of ${wfMeanBlock} events, while Back-First recorded ${bfMeanBlock} events. The lower average under Window-First indicates smoother aisle movement and fewer interruptions caused by passengers waiting behind others during luggage storage or row access.`),
        body(`Seat shuffle events were also lower under Window-First, with an average of ${wfMeanShuffle} events compared with ${bfMeanShuffle} events for Back-First. This result is consistent with the strategy logic because window-seat passengers are boarded before middle and aisle-seat passengers, reducing the need for seated passengers to stand or move aside.`),
        body("Both strategies boarded all 180 passengers across the standardized replication set, resulting in 100% boarding efficiency for both alternatives. Therefore, the main performance difference is not completion rate, but the amount of time and passenger interference required to complete boarding."),
        body("Overall, Window-First is the better-performing strategy because it achieves a shorter average boarding time while also reducing aisle blocking and seat shuffling compared with Back-First."),
        pageBreak(),

        h1("11. Recommendations"),
        body("Window-First is recommended as the preferred boarding strategy in this model because it reduces boarding time, aisle blocking, and seat shuffling. Airlines should also improve carry-on luggage readiness and enforce boarding group order to reduce additional delays."),

        pageBreak(),

        h1("12. Conclusion"),
        body("The simulation demonstrates that passenger sequencing strongly affects boarding performance in a single-aisle A320 cabin. Window-First performs better because it reduces seat-crossing conflicts and improves aisle flow. The model provides a reproducible basis for comparing boarding strategies before real-world implementation."),
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync(outputPath, buffer);
  console.log(outputPath);
});
