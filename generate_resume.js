const {
  Document, Packer, Paragraph, TextRun, AlignmentType, LevelFormat,
  BorderStyle, TabStopType, ExternalHyperlink
} = require('docx');
const fs = require('fs');

const NAVY  = "1F3864";
const BLACK = "000000";
const MID   = "404040";
const RULE  = "1F3864";
const RIGHT_TAB = 9360;

const hairline = () => new Paragraph({
  border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: RULE, space: 1 } },
  spacing: { before: 60, after: 80 },
  children: []
});

const sectionHeader = (text) => [
  new Paragraph({
    spacing: { before: 160, after: 40 },
    children: [new TextRun({ text, bold: true, size: 22, color: NAVY, font: "Calibri", allCaps: true })]
  }),
  hairline()
];

const jobHeader = (company, dates) => new Paragraph({
  tabStops: [{ type: TabStopType.RIGHT, position: RIGHT_TAB }],
  spacing: { before: 120, after: 20 },
  children: [
    new TextRun({ text: company, bold: true, size: 20, font: "Calibri", color: BLACK }),
    new TextRun({ text: "\t", font: "Calibri", size: 20 }),
    new TextRun({ text: dates, size: 18, font: "Calibri", color: MID, italics: true }),
  ]
});

const jobTitle = (title, location) => new Paragraph({
  tabStops: [{ type: TabStopType.RIGHT, position: RIGHT_TAB }],
  spacing: { before: 0, after: 40 },
  children: [
    new TextRun({ text: title, italics: true, size: 19, font: "Calibri", color: MID }),
    new TextRun({ text: "\t", font: "Calibri", size: 19 }),
    new TextRun({ text: location, italics: true, size: 18, font: "Calibri", color: MID }),
  ]
});

const bullet = (text) => new Paragraph({
  numbering: { reference: "bullets", level: 0 },
  spacing: { before: 30, after: 30 },
  children: [new TextRun({ text, size: 19, font: "Calibri", color: MID })]
});

const bulletBold = (boldPart, rest) => new Paragraph({
  numbering: { reference: "bullets", level: 0 },
  spacing: { before: 30, after: 30 },
  children: [
    new TextRun({ text: boldPart, bold: true, size: 19, font: "Calibri", color: MID }),
    new TextRun({ text: rest, size: 19, font: "Calibri", color: MID }),
  ]
});

const skillRow = (label, value) => new Paragraph({
  tabStops: [{ type: TabStopType.LEFT, position: 2200 }],
  spacing: { before: 28, after: 28 },
  children: [
    new TextRun({ text: label, bold: true, size: 19, font: "Calibri", color: BLACK }),
    new TextRun({ text: "\t", font: "Calibri", size: 19 }),
    new TextRun({ text: value, size: 19, font: "Calibri", color: MID }),
  ]
});

const doc = new Document({
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{
        level: 0,
        format: LevelFormat.BULLET,
        text: "\u2022",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 480, hanging: 240 } } }
      }]
    }]
  },
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 864, right: 1008, bottom: 864, left: 1008 }
      }
    },
    children: [

      // NAME
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 40 },
        children: [new TextRun({ text: "ANMOL SHARMA", bold: true, size: 36, font: "Calibri", color: NAVY })]
      }),

      // CONTACT
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 40 },
        children: [
          new TextRun({ text: "Philadelphia, PA  |  (215) 459-7044  |  anmolsharma3658@gmail.com  |  ", size: 18, font: "Calibri", color: MID }),
          new ExternalHyperlink({
            link: "https://www.linkedin.com/in/anmolsharma3658/",
            children: [new TextRun({ text: "LinkedIn", size: 18, font: "Calibri", color: "1155CC", underline: {} })]
          })
        ]
      }),

      hairline(),

      // SUMMARY
      ...sectionHeader("Professional Summary"),
      new Paragraph({
        spacing: { before: 40, after: 60 },
        children: [new TextRun({
          text: "Investment professional with direct experience in M&A financial due diligence, transaction services, and principal investing analytics across $2.5B+ in enterprise value. Proven ability to build and maintain complex Excel financial models, perform comprehensive valuation analyses (DCF, IRR, comparable companies, precedent transactions), and execute end-to-end due diligence workstreams. Background spans infrastructure-adjacent sectors including agritech, financial services, and energy. CFA Level II Candidate with an MBA in Finance (GPA: 4.00, Drexel University) and a track record of excellence across academic and professional contexts.",
          size: 19, font: "Calibri", color: MID
        })]
      }),

      // EDUCATION
      ...sectionHeader("Education"),

      new Paragraph({
        tabStops: [{ type: TabStopType.RIGHT, position: RIGHT_TAB }],
        spacing: { before: 100, after: 16 },
        children: [
          new TextRun({ text: "Drexel University \u2013 LeBow College of Business", bold: true, size: 20, font: "Calibri", color: BLACK }),
          new TextRun({ text: "\t", font: "Calibri", size: 20 }),
          new TextRun({ text: "Expected May 2026", size: 18, font: "Calibri", color: MID, italics: true }),
        ]
      }),
      new Paragraph({
        spacing: { before: 0, after: 40 },
        children: [new TextRun({ text: "Master of Business Administration (MBA), Finance  |  GPA: 4.00  |  Philadelphia, PA", italics: true, size: 19, font: "Calibri", color: MID })]
      }),

      new Paragraph({
        tabStops: [{ type: TabStopType.RIGHT, position: RIGHT_TAB }],
        spacing: { before: 80, after: 16 },
        children: [
          new TextRun({ text: "Narsee Monjee College of Commerce and Economics", bold: true, size: 20, font: "Calibri", color: BLACK }),
          new TextRun({ text: "\t", font: "Calibri", size: 20 }),
          new TextRun({ text: "2024", size: 18, font: "Calibri", color: MID, italics: true }),
        ]
      }),
      new Paragraph({
        spacing: { before: 0, after: 40 },
        children: [new TextRun({ text: "Bachelor of Business Administration, Finance  |  GPA: 4.00  |  Mumbai, India", italics: true, size: 19, font: "Calibri", color: MID })]
      }),

      // SKILLS
      ...sectionHeader("Skills"),

      skillRow("Financial Modeling:", "DCF, IRR, LBO concepts, EBITDA bridges, working capital peg, scenario/sensitivity analysis, Excel (advanced)"),
      skillRow("Transaction Experience:", "Buy-side & sell-side M&A, QoE reporting, due diligence, fairness opinions, closing adjustments"),
      skillRow("Valuation:", "Comparable company analysis, precedent transactions, DCF, risk-adjusted frameworks, portfolio valuation"),
      skillRow("Analytics:", "Python (Pandas, NumPy), SQL, Power BI, Tableau, Bloomberg Terminal, Microsoft Copilot"),
      skillRow("Sectors:", "Financial services, agritech, infrastructure-adjacent, technology, healthcare, consumer"),

      // EXPERIENCE
      ...sectionHeader("Professional Experience"),

      // JM Financial
      jobHeader("JM Financial", "Aug 2024 \u2013 Sep 2025"),
      jobTitle("Financial Due Diligence / Valuation Analyst (Rotational)", "Mumbai, India"),

      bullet("Executed comprehensive financial due diligence on 5+ M&A transactions totaling $2.5B+ in enterprise value; owned analytical workstreams from scoping through delivery, producing QoE reports that informed purchase price negotiations and deal structure for PE clients and institutional buyers."),
      bullet("Built and maintained dynamic Excel financial models including normalized EBITDA bridges, working capital peg calculations, net debt schedules, and multi-scenario sensitivity analyses used directly in live transaction negotiations."),
      bullet("Identified $45M+ in EBITDA adjustments (working capital normalizations, non-recurring items, revenue recognition issues) and $18M in contingent liabilities (off-balance-sheet exposures, contingent liabilities) through rigorous financial statement analysis, footnote review, and management interviews."),
      bullet("Performed comprehensive valuation analyses across buy-side and sell-side engagements ($800M+ aggregate): comparable company multiples, precedent transaction analysis, normalized cash flow projections, and DCF; contributed to fairness opinions and formal valuation reports."),
      bullet("Prepared investment committee materials, executive summaries, and transaction documentation; drafted purchase agreement sections covering financial representations, closing adjustments, and indemnity provisions in collaboration with legal and tax teams."),
      bullet("Monitored and assessed portfolio company performance across 4+ engagements: analyzed profit drivers, cost structures, and margin trends across technology, healthcare, and consumer sectors; identified key risks and opportunities that led to revised deal structures and $12M+ in value creation."),
      bullet("Valued 2,000+ crore ($240M+) in multi-asset investments using DCF, IRR, and risk-adjusted frameworks; engineered Python (Pandas, NumPy) and SQL pipelines to analyze cross-asset portfolios and back-test allocation models optimized for factor risk premia and volatility-adjusted sizing."),
      bullet("Supported execution of a $200M transaction through closing: financial analysis, stakeholder coordination, and deal documentation; managed 10+ concurrent workstreams with >95% on-time delivery."),

      // Bighaat
      jobHeader("Bighaat", "May 2021 \u2013 Aug 2021"),
      jobTitle("Advisory Intern", "Bengaluru, India"),

      bullet("Built financial projections, unit economics models, and investor-facing decks that contributed to securing 100 crores (~$12M) in growth capital; materials included CAC analysis, crop-wise profitability, and scenario-based revenue forecasts for institutional investor review."),
      bullet("Supported private equity and venture-style investment analysis: assisted senior professionals with manager and deal-level due diligence across growth equity, infrastructure-adjacent, and alternative strategies; maintained centralized deal flow log tracking pipeline status, investment thesis, diligence milestones, and decision outcomes."),
      bullet("Conducted thematic market research on private markets (PE, VC, real assets), synthesizing sector trends, capital flows, and risk factors into internal investment briefs."),
      bullet("Mapped order-to-cash workflows using Celonis process mining; identified 25%+ inefficiencies and developed an RPA automation roadmap projecting $4.2M in annual savings; presented to senior leadership with structured financial justification."),

      // Enactus
      jobHeader("Enactus International", "Aug 2022 \u2013 Apr 2023"),
      jobTitle("Business Development Intern", "Mumbai, India"),

      bullet("Conducted market feasibility and impact analysis for sustainability-focused ventures, evaluating unit economics, regulatory alignment, and long-term investment viability across conservation-linked business models."),
      bullet("Led fundraising and partner outreach, securing financing for multiple initiatives through targeted engagement with investors and institutional partners; developed pitch materials and managed stakeholder relationships through close."),

      // SELECTED PROJECTS
      ...sectionHeader("Selected Projects & Research"),

      bulletBold("ChainGate Capital: ", "Designed a blockchain-native private placement platform (Reg D / ERC-3643) targeting family office qualified purchasers; core thesis centered on compressing 45-60 day close cycles to 72 hours. Conducted competitive analysis, investor persona stress-testing, and produced institutional-grade strategy documents."),
      bulletBold("Japan Fiscal-Monetary Policy Interaction (Drexel ECON 560): ", "Built VAR/VECM econometric models on 20 years of quarterly data to analyze macroeconomic transmission mechanisms; produced structured research presentation. Earned 99/100 (A+)."),
      bulletBold("Aviation Sector Profitability Analysis: ", "Modeled airline cost structures, leverage sensitivity, and tax pass-through using Python and Monte Carlo simulation; stress-tested margin VAR under fuel, FX, and traffic shocks with direct implications for credit and infrastructure investment analysis."),

      // CERTIFICATIONS & LEADERSHIP
      ...sectionHeader("Certifications & Leadership"),

      bullet("CFA Level II Candidate \u2013 CFA Institute Access Scholarship Recipient (2023, 2024)"),
      bullet('Winner, \u201cGold Bank\u201d Business Idea Competition \u2014 Intent (2022)'),
      bullet("Head Boy (2020\u20132021) & Vice Head Boy (2019\u20132020), Academic World School  |  Interstate Public Speaking Runner-Up, Oxford Society (2019)"),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/mnt/user-data/outputs/Anmol_Sharma_Brookfield_Resume.docx", buffer);
  console.log("Done.");
});
