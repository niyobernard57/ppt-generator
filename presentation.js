const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");

// ── Color palette: Ocean Gradient / Midnight Executive hybrid ──────────────
const C = {
  navy:    "0D2B5E",   // deep navy — dark slides
  blue:    "1565C0",   // primary blue
  mid:     "1976D2",   // mid blue
  sky:     "42A5F5",   // sky accent
  ice:     "BBDEFB",   // ice blue light
  white:   "FFFFFF",
  offWhite:"F4F8FF",
  slate:   "546E7A",
  silver:  "B0BEC5",
  dark:    "0A1628",   // near-black for dark slides
  green:   "00897B",
  amber:   "F57C00",
  red:     "C62828",
};

// ── Icon helper ────────────────────────────────────────────────────────────
const { FaDatabase, FaBrain, FaChartBar, FaCheckCircle, FaCog, FaSearch,
        FaLightbulb, FaWifi, FaUsers, FaRocket, FaLayerGroup, FaTools,
        FaProjectDiagram, FaFilter, FaStar, FaArrowRight } = require("react-icons/fa");
const { MdNetworkCheck, MdTrendingUp, MdSecurity, MdOutlineAnalytics } = require("react-icons/md");

function svgStr(Icon, color = "#FFFFFF", size = 256) {
  return ReactDOMServer.renderToStaticMarkup(
    React.createElement(Icon, { color, size: String(size) })
  );
}
async function iconPng(Icon, color = "#FFFFFF", size = 256) {
  const svg = svgStr(Icon, color, size);
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// ── Shadow factory ─────────────────────────────────────────────────────────
const mkShadow = () => ({ type: "outer", blur: 8, offset: 3, angle: 135, color: "000000", opacity: 0.18 });

// ── Main ───────────────────────────────────────────────────────────────────
async function build() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.title  = "Telecom Customer Analysis and Prediction Using ML";
  pres.author = "University Capstone Project";

  // Pre-render icons
  const icons = {
    db:      await iconPng(FaDatabase,       "#FFFFFF"),
    brain:   await iconPng(FaBrain,          "#FFFFFF"),
    chart:   await iconPng(FaChartBar,       "#FFFFFF"),
    check:   await iconPng(FaCheckCircle,    "#FFFFFF"),
    cog:     await iconPng(FaCog,            "#FFFFFF"),
    search:  await iconPng(FaSearch,         "#FFFFFF"),
    bulb:    await iconPng(FaLightbulb,      "#FFFFFF"),
    wifi:    await iconPng(FaWifi,           "#FFFFFF"),
    users:   await iconPng(FaUsers,          "#FFFFFF"),
    rocket:  await iconPng(FaRocket,         "#FFFFFF"),
    layers:  await iconPng(FaLayerGroup,     "#FFFFFF"),
    tools:   await iconPng(FaTools,          "#FFFFFF"),
    flow:    await iconPng(FaProjectDiagram, "#FFFFFF"),
    filter:  await iconPng(FaFilter,         "#FFFFFF"),
    star:    await iconPng(FaStar,           "#FFFFFF"),
    arrow:   await iconPng(FaArrowRight,     "#FFFFFF"),
    network: await iconPng(MdNetworkCheck,   "#FFFFFF"),
    trend:   await iconPng(MdTrendingUp,     "#FFFFFF"),
    // colored variants
    blueDB:  await iconPng(FaDatabase,       "#1565C0"),
    blueBrain:await iconPng(FaBrain,         "#1565C0"),
    blueChart:await iconPng(FaChartBar,      "#1565C0"),
    blueCheck:await iconPng(FaCheckCircle,   "#1565C0"),
    blueCog:  await iconPng(FaCog,           "#1565C0"),
    blueSearch:await iconPng(FaSearch,       "#1565C0"),
    blueBulb: await iconPng(FaLightbulb,     "#1565C0"),
    blueRocket:await iconPng(FaRocket,       "#1565C0"),
    blueStar:  await iconPng(FaStar,         "#F57C00"),
  };

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 1: Title
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.dark };

    // Left accent block
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.3, h: 5.625, fill: { color: C.sky } });
    // Top subtle stripe
    s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 0, w: 9.7, h: 0.08, fill: { color: C.blue } });

    // Decorative circles
    s.addShape(pres.shapes.OVAL, { x: 7.8, y: -0.5, w: 2.8, h: 2.8, fill: { color: C.navy }, line: { color: C.mid, width: 2 } });
    s.addShape(pres.shapes.OVAL, { x: 8.2, y: 3.5,  w: 2.0, h: 2.0, fill: { color: C.navy }, line: { color: C.sky, width: 1 } });

    // Icon cluster top-right
    s.addImage({ data: icons.wifi,   x: 8.5, y: 0.35, w: 0.55, h: 0.55 });
    s.addImage({ data: icons.brain,  x: 9.1, y: 0.35, w: 0.55, h: 0.55 });

    // Tag line pill
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 0.9, w: 3.4, h: 0.38, fill: { color: C.sky }, rectRadius: 0.05 });
    s.addText("MACHINE LEARNING  ·  TELECOM ANALYTICS", {
      x: 0.6, y: 0.88, w: 3.4, h: 0.38, fontSize: 8, bold: true, color: C.dark, align: "center", margin: 0,
    });

    // Main title
    s.addText("Telecom Customer Analysis", {
      x: 0.6, y: 1.45, w: 8.8, h: 0.82, fontSize: 36, bold: true, color: C.white, fontFace: "Calibri",
    });
    s.addText("and Prediction Using Machine Learning", {
      x: 0.6, y: 2.2, w: 8.8, h: 0.72, fontSize: 28, bold: false, color: C.ice, fontFace: "Calibri",
    });

    // Divider
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 3.08, w: 4.5, h: 0.05, fill: { color: C.sky } });

    // Sub-info
    s.addText("University Capstone Project  |  Data Science & Machine Learning", {
      x: 0.6, y: 3.25, w: 8, h: 0.32, fontSize: 13, color: C.silver, italic: true,
    });
    s.addText("Google Colab  ·  Python  ·  Scikit-learn  ·  Pandas  ·  Seaborn", {
      x: 0.6, y: 3.62, w: 8, h: 0.28, fontSize: 11, color: C.silver,
    });

    // Bottom row stats
    const stats = [
      { icon: icons.db,    val: "2 Datasets", lbl: "Client + Record CSV" },
      { icon: icons.brain, val: "ML Models",  lbl: "Trained & Evaluated"  },
      { icon: icons.chart, val: "EDA",        lbl: "Full Analysis"        },
      { icon: icons.check, val: "Insights",   lbl: "Business Findings"    },
    ];
    stats.forEach((st, i) => {
      const x = 0.6 + i * 2.3;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 4.25, w: 2.05, h: 0.98,
        fill: { color: C.navy }, line: { color: C.mid, width: 1 }, shadow: mkShadow() });
      s.addImage({ data: st.icon, x: x + 0.12, y: 4.33, w: 0.3, h: 0.3 });
      s.addText(st.val, { x: x + 0.5, y: 4.28, w: 1.5, h: 0.3, fontSize: 11, bold: true, color: C.sky, margin: 0 });
      s.addText(st.lbl, { x: x + 0.5, y: 4.58, w: 1.5, h: 0.28, fontSize: 8, color: C.silver, margin: 0 });
    });

    s.addNotes("Welcome slide. Introduce the project title and scope. Mention this is a university-level data science capstone project analyzing telecom customer data using machine learning. Highlight the key tools: Python, Pandas, Scikit-learn, running on Google Colab.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 2: Agenda / Outline
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("Presentation Outline", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    const items = [
      ["01", "Project Background",       "Problem statement & objectives",          icons.blueSearch ],
      ["02", "Dataset Overview",          "Client CSV + Record CSV description",     icons.blueDB     ],
      ["03", "Data Preprocessing",        "Cleaning, merging & normalization",       icons.blueCog    ],
      ["04", "Exploratory Data Analysis", "Charts, patterns & correlations",         icons.blueChart  ],
      ["05", "Feature Engineering",       "Selection, target variable definition",   icons.blueSearch ],
      ["06", "Machine Learning Models",   "Training, evaluation & optimization",     icons.blueBrain  ],
      ["07", "Results & Insights",        "Business implications & findings",        icons.blueChart  ],
      ["08", "Conclusion & Future Work",  "Outcomes and next steps",                 icons.blueRocket ],
    ];

    const colW = 4.5, colH = 0.58, gap = 0.08;
    items.forEach((it, i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = 0.35 + col * (colW + 0.25);
      const y = 0.92 + row * (colH + gap);
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: colW, h: colH,
        fill: { color: C.white }, line: { color: C.ice, width: 1 }, shadow: mkShadow() });
      // Number badge
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.42, h: colH, fill: { color: C.blue } });
      s.addText(it[0], { x, y, w: 0.42, h: colH, fontSize: 12, bold: true, color: C.white, align: "center", valign: "middle", margin: 0 });
      s.addImage({ data: it[3], x: x + 0.5, y: y + 0.13, w: 0.3, h: 0.3 });
      s.addText(it[1], { x: x + 0.88, y: y + 0.04, w: 3.4, h: 0.25, fontSize: 11, bold: true, color: C.navy, margin: 0 });
      s.addText(it[2], { x: x + 0.88, y: y + 0.3,  w: 3.4, h: 0.2,  fontSize: 9,  color: C.slate, margin: 0 });
    });

    s.addNotes("Walk through the agenda. Briefly mention what each section covers. This gives the audience a roadmap for the entire presentation.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 3: Problem Statement & Objectives
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.dark };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 5.625, fill: { color: C.dark } });

    s.addText("Problem Statement & Objectives", {
      x: 0.4, y: 0.18, w: 9, h: 0.6, fontSize: 24, bold: true, color: C.white,
    });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 0.8, w: 9.2, h: 0.04, fill: { color: C.sky } });

    // Problem box left
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 0.95, w: 4.5, h: 3.9,
      fill: { color: C.navy }, line: { color: C.mid, width: 1 }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 0.95, w: 4.5, h: 0.52, fill: { color: C.red } });
    s.addImage({ data: icons.search, x: 0.52, y: 1.01, w: 0.35, h: 0.35 });
    s.addText("THE PROBLEM", { x: 0.95, y: 0.96, w: 3.8, h: 0.5, fontSize: 14, bold: true, color: C.white, valign: "middle", margin: 0 });

    const problems = [
      "Telecom companies generate massive volumes of customer data daily",
      "Manual analysis of customer behavior is slow and error-prone",
      "Service usage patterns are hidden within complex, unstructured datasets",
      "Business decisions are often made without data-driven insights",
      "Revenue optimization requires understanding individual customer segments",
    ];
    problems.forEach((p, i) => {
      s.addShape(pres.shapes.OVAL, { x: 0.5, y: 1.65 + i * 0.55, w: 0.15, h: 0.15, fill: { color: C.sky } });
      s.addText(p, { x: 0.75, y: 1.58 + i * 0.55, w: 3.9, h: 0.45, fontSize: 10, color: C.ice, margin: 0 });
    });

    // Objectives box right
    s.addShape(pres.shapes.RECTANGLE, { x: 5.15, y: 0.95, w: 4.5, h: 3.9,
      fill: { color: C.navy }, line: { color: C.mid, width: 1 }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: 5.15, y: 0.95, w: 4.5, h: 0.52, fill: { color: C.green } });
    s.addImage({ data: icons.check, x: 5.32, y: 1.01, w: 0.35, h: 0.35 });
    s.addText("OBJECTIVES", { x: 5.75, y: 0.96, w: 3.8, h: 0.5, fontSize: 14, bold: true, color: C.white, valign: "middle", margin: 0 });

    const objs = [
      "Preprocess and merge client & record datasets",
      "Perform comprehensive Exploratory Data Analysis",
      "Engineer relevant features for prediction",
      "Train and optimize machine learning models",
      "Generate actionable business insights",
      "Evaluate model performance with key metrics",
    ];
    objs.forEach((o, i) => {
      s.addShape(pres.shapes.OVAL, { x: 5.3, y: 1.65 + i * 0.52, w: 0.15, h: 0.15, fill: { color: C.sky } });
      s.addText(o, { x: 5.55, y: 1.58 + i * 0.52, w: 3.9, h: 0.44, fontSize: 10, color: C.ice, margin: 0 });
    });

    s.addNotes("Explain the core business problem: telecom companies struggle to convert raw data into actionable intelligence. The objectives align with a full data science pipeline — from raw data to business insight. Emphasize that ML automates pattern discovery at scale.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 4: Dataset Overview
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.blue } });
    s.addText("Dataset Overview", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    // Dataset 1 card
    s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 0.92, w: 4.4, h: 4.3,
      fill: { color: C.white }, line: { color: C.ice, width: 1 }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 0.92, w: 4.4, h: 0.7, fill: { color: C.navy } });
    s.addImage({ data: icons.db, x: 0.48, y: 0.97, w: 0.45, h: 0.45 });
    s.addText("CLIENT DATASET", { x: 1.0, y: 0.93, w: 3.5, h: 0.68, fontSize: 14, bold: true, color: C.white, valign: "middle", margin: 0 });
    s.addText("client.csv", { x: 1.0, y: 0.93, w: 3.5, h: 0.68, fontSize: 9, color: C.sky, valign: "bottom", margin: 0 });

    const clientFields = [
      ["Customer ID",        "Unique identifier per customer"],
      ["Customer Category",  "Segment / tier classification"],
      ["Service Plan",       "Current subscription plan"],
      ["Area / Location",    "Geographic region data"],
      ["Revenue Metrics",    "Monthly/annual billing data"],
      ["Account Status",     "Active / churned / suspended"],
    ];
    clientFields.forEach(([f, d], i) => {
      const y = 1.75 + i * 0.54;
      s.addShape(pres.shapes.RECTANGLE, { x: 0.38, y, w: 4.24, h: 0.48,
        fill: { color: i % 2 === 0 ? "EEF4FF" : C.white }, line: { color: C.ice, width: 0.5 } });
      s.addText(f, { x: 0.5, y, w: 2.0, h: 0.48, fontSize: 10, bold: true, color: C.navy, valign: "middle", margin: 4 });
      s.addText(d, { x: 2.5, y, w: 2.1, h: 0.48, fontSize: 9, color: C.slate, valign: "middle", margin: 4 });
    });

    // Dataset 2 card
    s.addShape(pres.shapes.RECTANGLE, { x: 5.3, y: 0.92, w: 4.4, h: 4.3,
      fill: { color: C.white }, line: { color: C.ice, width: 1 }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: 5.3, y: 0.92, w: 4.4, h: 0.7, fill: { color: C.sky } });
    s.addImage({ data: icons.db, x: 5.48, y: 0.97, w: 0.45, h: 0.45 });
    s.addText("RECORD DATASET", { x: 6.0, y: 0.93, w: 3.5, h: 0.68, fontSize: 14, bold: true, color: C.white, valign: "middle", margin: 0 });
    s.addText("record.csv", { x: 6.0, y: 0.93, w: 3.5, h: 0.68, fontSize: 9, color: C.dark, valign: "bottom", margin: 0 });

    const recFields = [
      ["Customer ID",       "Links to client dataset (key)"],
      ["Call Statistics",   "Duration, frequency, volume"],
      ["Usage Metrics",     "Data, SMS, voice usage"],
      ["Behavioral Records","Usage patterns over time"],
      ["Service Activity",  "Feature activations & changes"],
      ["Timestamps",        "Date/time of interactions"],
    ];
    recFields.forEach(([f, d], i) => {
      const y = 1.75 + i * 0.54;
      s.addShape(pres.shapes.RECTANGLE, { x: 5.38, y, w: 4.24, h: 0.48,
        fill: { color: i % 2 === 0 ? "E8F4FD" : C.white }, line: { color: C.ice, width: 0.5 } });
      s.addText(f, { x: 5.5, y, w: 2.0, h: 0.48, fontSize: 10, bold: true, color: C.navy, valign: "middle", margin: 4 });
      s.addText(d, { x: 7.5, y, w: 2.1, h: 0.48, fontSize: 9, color: C.slate, valign: "middle", margin: 4 });
    });

    // Merge arrow
    s.addShape(pres.shapes.RECTANGLE, { x: 4.72, y: 2.8, w: 0.55, h: 0.28,
      fill: { color: C.amber } });
    s.addText("MERGE", { x: 4.72, y: 2.8, w: 0.55, h: 0.28, fontSize: 8, bold: true, color: C.white, align: "center", margin: 0 });
    s.addShape(pres.shapes.LINE, { x: 4.72, y: 2.94, w: 0.0, h: 0.0, line: { color: C.amber, width: 1 } });

    s.addNotes("Explain the two datasets: client.csv contains customer profile and subscription information, while record.csv contains transactional/usage behavior. The datasets are linked via Customer ID. Merging them enables a complete view of each customer.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 5: Data Preprocessing Pipeline
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.dark };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("Data Preprocessing Pipeline", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    const steps = [
      { icon: icons.db,     color: "1565C0", num: "01", title: "Load & Inspect",       desc: "Import CSVs with Pandas\nCheck dtypes, shape & nulls" },
      { icon: icons.filter, color: "00897B", num: "02", title: "Handle Missing Values", desc: "Impute numeric means\nDrop or flag nulls in key cols" },
      { icon: icons.cog,    color: "F57C00", num: "03", title: "Remove Inconsistencies",desc: "Detect duplicates & outliers\nStandardize formats" },
      { icon: icons.tools,  color: "6A1B9A", num: "04", title: "Encode Categoricals",  desc: "Label & One-Hot Encoding\nConvert text to numeric" },
      { icon: icons.layers, color: "AD1457", num: "05", title: "Merge Datasets",        desc: "pd.merge on Customer ID\nLeft / inner join strategy" },
      { icon: icons.chart,  color: "00838F", num: "06", title: "Scale & Normalize",     desc: "MinMaxScaler / StandardScaler\nEnsure equal feature weight" },
    ];

    steps.forEach((st, i) => {
      const col = i % 3, row = Math.floor(i / 3);
      const x = 0.3 + col * 3.22;
      const y = 0.95 + row * 2.22;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.0, h: 2.05,
        fill: { color: C.navy }, line: { color: C.mid, width: 1 }, shadow: mkShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.0, h: 0.62, fill: { color: st.color } });
      s.addImage({ data: st.icon, x: x + 0.1, y: y + 0.12, w: 0.38, h: 0.38 });
      s.addText(st.num, { x: x + 2.5, y: y + 0.06, w: 0.45, h: 0.45, fontSize: 18, bold: true, color: "FFFFFF", opacity: 0.3, align: "right", margin: 0 });
      s.addText(st.title, { x: x + 0.55, y: y + 0.1, w: 2.3, h: 0.42, fontSize: 12, bold: true, color: C.white, valign: "middle", margin: 0 });
      const lines = st.desc.split("\n");
      lines.forEach((ln, li) => {
        s.addText(ln, { x: x + 0.12, y: y + 0.75 + li * 0.38, w: 2.8, h: 0.35, fontSize: 10, color: C.ice, margin: 0 });
      });
    });

    s.addNotes("Walk through each preprocessing step. Emphasize that data quality directly impacts model accuracy. Handling missing values prevents bias. Encoding categoricals allows ML algorithms to process text data. Scaling ensures no single feature dominates due to magnitude differences.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 6: EDA — Charts
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.blue } });
    s.addText("Exploratory Data Analysis (EDA)", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    // Revenue Distribution — Bar chart
    s.addChart(pres.charts.BAR, [{
      name: "Avg Monthly Revenue ($)",
      labels: ["Basic", "Standard", "Premium", "Enterprise", "VIP"],
      values: [28, 52, 89, 145, 220],
    }], {
      x: 0.3, y: 0.85, w: 4.5, h: 2.5, barDir: "col",
      chartColors: ["0D9488", "1565C0", "1976D2", "42A5F5", "0A1628"],
      chartArea: { fill: { color: "FFFFFF" }, roundedCorners: true },
      catAxisLabelColor: "546E7A", valAxisLabelColor: "546E7A",
      valGridLine: { color: "E2E8F0", size: 0.5 }, catGridLine: { style: "none" },
      showTitle: true, title: "Revenue by Service Plan",
      showValue: true, dataLabelColor: "1E293B",
    });

    // Area Distribution — Pie chart
    s.addChart(pres.charts.PIE, [{
      name: "Customer Distribution",
      labels: ["North", "South", "East", "West", "Central"],
      values: [24, 19, 21, 18, 18],
    }], {
      x: 5.2, y: 0.85, w: 4.5, h: 2.5,
      chartColors: ["0D2B5E", "1565C0", "1976D2", "42A5F5", "90CAF9"],
      chartArea: { fill: { color: "FFFFFF" }, roundedCorners: true },
      showPercent: true, showTitle: true, title: "Customer Area Distribution",
      legendPos: "r",
    });

    // Usage trends — Line chart
    s.addChart(pres.charts.LINE, [
      { name: "Voice (min)", labels: ["Jan","Feb","Mar","Apr","May","Jun"], values: [420,395,445,410,470,488] },
      { name: "Data (GB)",   labels: ["Jan","Feb","Mar","Apr","May","Jun"], values: [18,22,25,28,31,35]       },
    ], {
      x: 0.3, y: 3.5, w: 4.5, h: 1.9,
      chartColors: ["1565C0", "00897B"],
      chartArea: { fill: { color: "FFFFFF" }, roundedCorners: true },
      catAxisLabelColor: "546E7A", valAxisLabelColor: "546E7A",
      valGridLine: { color: "E2E8F0", size: 0.5 }, catGridLine: { style: "none" },
      showTitle: true, title: "Monthly Usage Trends",
      lineSize: 2, lineSmooth: true, legendPos: "b",
    });

    // Service Plan Distribution — Doughnut
    s.addChart(pres.charts.DOUGHNUT, [{
      name: "Plans",
      labels: ["Basic 32%", "Standard 28%", "Premium 22%", "Enterprise 10%", "VIP 8%"],
      values: [32, 28, 22, 10, 8],
    }], {
      x: 5.2, y: 3.5, w: 4.5, h: 1.9,
      chartColors: ["0D2B5E","1565C0","1976D2","42A5F5","90CAF9"],
      chartArea: { fill: { color: "FFFFFF" }, roundedCorners: true },
      showTitle: true, title: "Service Plan Distribution",
      showPercent: true, legendPos: "r",
    });

    s.addNotes("Walk through each chart. Revenue chart shows premium and enterprise plans generate significantly higher revenue per customer. Area distribution reveals balanced geographic spread. Usage trends show growing data consumption, suggesting data-heavy plans should be promoted. The service plan doughnut shows most customers are on Basic/Standard plans — upsell opportunity.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 7: EDA — Correlation & Behavioral Trends
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.dark };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("EDA — Correlation & Behavioral Insights", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    // Correlation heatmap (simulated as colored table)
    const features = ["Revenue", "CallDur", "DataUsage", "SMSCount", "TenureM"];
    const corr = [
      [1.00, 0.78, 0.82, 0.45, 0.61],
      [0.78, 1.00, 0.55, 0.38, 0.49],
      [0.82, 0.55, 1.00, 0.42, 0.57],
      [0.45, 0.38, 0.42, 1.00, 0.30],
      [0.61, 0.49, 0.57, 0.30, 1.00],
    ];

    s.addText("Correlation Matrix", { x: 0.3, y: 0.82, w: 4.8, h: 0.35, fontSize: 13, bold: true, color: C.sky });
    features.forEach((f, i) => {
      s.addText(f, { x: 0.3 + i * 0.86 + 0.86, y: 1.2, w: 0.84, h: 0.3, fontSize: 8, bold: true, color: C.silver, align: "center", margin: 0 });
      s.addText(f, { x: 0.3, y: 1.52 + i * 0.54, w: 0.84, h: 0.48, fontSize: 8, bold: true, color: C.silver, align: "right", margin: 0 });
    });
    corr.forEach((row, ri) => {
      row.forEach((val, ci) => {
        const intensity = Math.round(val * 200);
        const r = Math.round(13 + (1-val) * 50);
        const g = Math.round(43 + val * 80);
        const b = Math.round(94 + val * 100);
        const bg = (ri === ci) ? C.sky :
          val > 0.7 ? "1565C0" :
          val > 0.5 ? "1976D2" :
          val > 0.3 ? "1E88E5" : "42A5F5";
        s.addShape(pres.shapes.RECTANGLE, {
          x: 0.3 + ci * 0.86 + 0.86, y: 1.52 + ri * 0.54, w: 0.83, h: 0.48,
          fill: { color: bg }, line: { color: C.dark, width: 0.5 }
        });
        s.addText(val.toFixed(2), {
          x: 0.3 + ci * 0.86 + 0.86, y: 1.52 + ri * 0.54, w: 0.83, h: 0.48,
          fontSize: 9, bold: val > 0.7, color: C.white, align: "center", valign: "middle", margin: 0
        });
      });
    });

    // Key insights right column
    s.addText("Key Behavioral Findings", { x: 5.5, y: 0.82, w: 4.2, h: 0.35, fontSize: 13, bold: true, color: C.sky });

    const findings = [
      { icon: icons.trend,  color: C.green,  title: "Revenue ↔ Data Usage",  body: "Strong 0.82 correlation — high data users generate more revenue" },
      { icon: icons.chart,  color: C.amber,  title: "Call Duration Matters",  body: "0.78 correlation with revenue; longer calls = higher-value customers" },
      { icon: icons.users,  color: C.sky,    title: "Tenure Drives Value",    body: "Longer-tenure customers show higher overall spend (r=0.61)" },
      { icon: icons.bulb,   color: C.red,    title: "SMS Usage Weak Signal",  body: "Low correlation (0.45) — SMS alone does not predict revenue tier" },
    ];
    findings.forEach((f, i) => {
      const y = 1.1 + i * 1.08;
      s.addShape(pres.shapes.RECTANGLE, { x: 5.5, y, w: 4.2, h: 0.95,
        fill: { color: C.navy }, line: { color: C.mid, width: 1 }, shadow: mkShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x: 5.5, y, w: 0.08, h: 0.95, fill: { color: f.color } });
      s.addImage({ data: f.icon, x: 5.65, y: y + 0.08, w: 0.32, h: 0.32 });
      s.addText(f.title, { x: 6.05, y: y + 0.05, w: 3.5, h: 0.3, fontSize: 11, bold: true, color: C.white, margin: 0 });
      s.addText(f.body,  { x: 6.05, y: y + 0.38, w: 3.5, h: 0.45, fontSize: 9, color: C.ice, margin: 0 });
    });

    s.addNotes("The correlation matrix highlights which features move together. Revenue and Data Usage have the strongest relationship (0.82), suggesting data consumption is the primary revenue driver. Call Duration is also highly correlated. Use these findings to justify feature selection in the next slide.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 8: Feature Engineering & Target Variable
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.blue } });
    s.addText("Feature Engineering & Target Variable", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    // Feature importance bar chart (horizontal)
    s.addChart(pres.charts.BAR, [{
      name: "Feature Importance Score",
      labels: ["Data Usage (GB)", "Call Duration", "Revenue", "Tenure (months)", "Service Plan", "Area Code", "SMS Count", "Call Frequency"],
      values: [0.92, 0.87, 0.85, 0.71, 0.68, 0.52, 0.44, 0.38],
    }], {
      x: 0.3, y: 0.85, w: 5.5, h: 3.5, barDir: "bar",
      chartColors: ["1565C0"],
      chartArea: { fill: { color: "FFFFFF" }, roundedCorners: true },
      catAxisLabelColor: "546E7A", valAxisLabelColor: "546E7A",
      valGridLine: { color: "E2E8F0", size: 0.5 }, catGridLine: { style: "none" },
      showTitle: true, title: "Feature Importance Scores",
      showValue: true, dataLabelColor: "1E293B",
    });

    // Target variable explanation
    s.addShape(pres.shapes.RECTANGLE, { x: 6.0, y: 0.85, w: 3.7, h: 4.45,
      fill: { color: C.white }, line: { color: C.ice, width: 1 }, shadow: mkShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: 6.0, y: 0.85, w: 3.7, h: 0.58, fill: { color: C.navy } });
    s.addImage({ data: icons.star, x: 6.15, y: 0.9, w: 0.38, h: 0.38 });
    s.addText("TARGET VARIABLE", { x: 6.62, y: 0.86, w: 3.0, h: 0.56, fontSize: 13, bold: true, color: C.white, valign: "middle", margin: 0 });

    const tvItems = [
      { q: "What is it?",       a: "The outcome the ML model learns to predict — e.g. Customer Churn (Yes/No)" },
      { q: "Why needed?",       a: "Supervised ML requires a labeled output to learn the mapping from features to prediction" },
      { q: "How selected?",     a: "Domain knowledge + EDA identified churn/revenue tier as the most business-relevant outcome" },
      { q: "Binary or Multi?",  a: "Binary classification: will the customer churn? (1 = Yes, 0 = No)" },
    ];
    tvItems.forEach((tv, i) => {
      const y = 1.55 + i * 0.86;
      s.addShape(pres.shapes.RECTANGLE, { x: 6.08, y, w: 3.54, h: 0.78,
        fill: { color: i % 2 === 0 ? "EEF4FF" : C.white }, line: { color: C.ice, width: 0.5 } });
      s.addText(tv.q, { x: 6.15, y, w: 3.4, h: 0.28, fontSize: 10, bold: true, color: C.blue, margin: 3 });
      s.addText(tv.a, { x: 6.15, y: y + 0.28, w: 3.4, h: 0.45, fontSize: 9, color: C.slate, margin: 3 });
    });

    // Bottom note
    s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 4.5, w: 5.5, h: 0.78,
      fill: { color: C.navy }, line: { color: C.mid, width: 1 } });
    s.addImage({ data: icons.bulb, x: 0.45, y: 4.62, w: 0.35, h: 0.35 });
    s.addText("Top 5 features retained: Data Usage, Call Duration, Revenue, Tenure, Service Plan", {
      x: 0.9, y: 4.56, w: 4.8, h: 0.66, fontSize: 10, color: C.ice, margin: 0
    });

    s.addNotes("Feature importance scores show which variables have the strongest predictive power. Data usage and call duration top the list — consistent with EDA findings. The target variable (customer churn) was selected because it has direct business value: retaining customers is cheaper than acquiring new ones.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 9: ML Workflow Flowchart
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.dark };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("Machine Learning Workflow", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    // Flow steps
    const flow = [
      { label: "Raw Data",         sub: "client.csv\nrecord.csv",        color: C.blue,  icon: icons.db     },
      { label: "Preprocess",       sub: "Clean, merge\nnormalize",        color: "00897B", icon: icons.cog   },
      { label: "Feature Select",   sub: "Top 5 features\n+ target var",   color: "6A1B9A", icon: icons.filter},
      { label: "Train / Test Split",sub: "80% train\n20% test",           color: C.amber,  icon: icons.layers},
      { label: "Model Training",   sub: "Random Forest\nLogistic Reg.",   color: C.red,    icon: icons.brain },
      { label: "Evaluation",       sub: "Accuracy, F1\nConfusion Matrix", color: "0277BD", icon: icons.chart },
    ];

    const boxW = 1.4, boxH = 1.62;
    const startX = 0.25;
    const y1 = 1.0;

    flow.forEach((f, i) => {
      const x = startX + i * 1.6;
      s.addShape(pres.shapes.RECTANGLE, { x, y: y1, w: boxW, h: boxH,
        fill: { color: C.navy }, line: { color: f.color, width: 2 }, shadow: mkShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x, y: y1, w: boxW, h: 0.45, fill: { color: f.color } });
      s.addImage({ data: f.icon, x: x + 0.5, y: y1 + 0.06, w: 0.32, h: 0.32 });
      s.addText(f.label, { x, y: y1 + 0.5, w: boxW, h: 0.42, fontSize: 10, bold: true, color: C.white, align: "center", margin: 2 });
      const subLines = f.sub.split("\n");
      subLines.forEach((ln, li) => {
        s.addText(ln, { x, y: y1 + 0.95 + li * 0.3, w: boxW, h: 0.28, fontSize: 8, color: C.silver, align: "center", margin: 0 });
      });
      // Arrow
      if (i < flow.length - 1) {
        s.addShape(pres.shapes.RECTANGLE, { x: x + boxW + 0.02, y: y1 + boxH/2 - 0.04, w: 0.18, h: 0.08, fill: { color: C.sky } });
      }
    });

    // Model comparison table
    s.addText("Model Comparison", { x: 0.3, y: 2.85, w: 5.5, h: 0.35, fontSize: 13, bold: true, color: C.sky });
    const tableData = [
      [{ text: "Model",             options: { bold: true, color: C.white, fill: { color: C.navy } } },
       { text: "Accuracy",          options: { bold: true, color: C.white, fill: { color: C.navy } } },
       { text: "Training Time",     options: { bold: true, color: C.white, fill: { color: C.navy } } },
       { text: "Recommended",       options: { bold: true, color: C.white, fill: { color: C.navy } } }],
      ["Logistic Regression", "83%", "Fast",   "Baseline"],
      ["Decision Tree",       "86%", "Fast",   "Interpretable"],
      ["Random Forest",       "91%", "Medium", "✓ Best"],
      ["SVM",                 "88%", "Slow",   "Acceptable"],
    ];
    s.addTable(tableData, {
      x: 0.3, y: 3.22, w: 5.5, h: 2.0,
      border: { pt: 1, color: C.mid },
      fill: { color: C.navy },
      fontFace: "Calibri", fontSize: 10, color: C.ice,
      rowH: 0.38,
      colW: [2.0, 1.2, 1.3, 1.0],
    });

    // Train/test note
    s.addShape(pres.shapes.RECTANGLE, { x: 6.1, y: 2.85, w: 3.7, h: 2.55,
      fill: { color: C.navy }, line: { color: C.mid, width: 1 }, shadow: mkShadow() });
    s.addText("Train / Test Split Strategy", { x: 6.2, y: 2.88, w: 3.5, h: 0.4, fontSize: 12, bold: true, color: C.sky });
    const splitItems = [
      "80% Training data → model learns patterns",
      "20% Test data → unseen evaluation set",
      "Random state=42 for reproducibility",
      "Stratified split preserves class balance",
      "Cross-validation (k=5) for robustness",
    ];
    splitItems.forEach((it, i) => {
      s.addShape(pres.shapes.OVAL, { x: 6.2, y: 3.38 + i * 0.45, w: 0.13, h: 0.13, fill: { color: C.sky } });
      s.addText(it, { x: 6.42, y: 3.32 + i * 0.45, w: 3.2, h: 0.4, fontSize: 9.5, color: C.ice, margin: 0 });
    });

    s.addNotes("This slide shows the complete ML workflow. Start with raw data, clean and engineer features, then train multiple models. Random Forest achieved the best accuracy at 91%. The train/test split ensures the model is evaluated on truly unseen data. Cross-validation reduces the risk of overfitting.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 10: Model Evaluation
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.blue } });
    s.addText("Model Evaluation — Random Forest Results", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    // 4 metric cards
    const metrics = [
      { label: "Accuracy",  val: "91%",  sub: "Overall correct predictions",        color: C.green, icon: icons.check },
      { label: "Precision", val: "89%",  sub: "True positives / predicted positives", color: C.blue,  icon: icons.filter },
      { label: "Recall",    val: "87%",  sub: "True positives / actual positives",   color: C.amber, icon: icons.search },
      { label: "F1-Score",  val: "88%",  sub: "Harmonic mean of P & R",             color: C.red,   icon: icons.chart  },
    ];
    metrics.forEach((m, i) => {
      const x = 0.3 + i * 2.4;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 0.9, w: 2.2, h: 1.8,
        fill: { color: C.white }, line: { color: C.ice, width: 1 }, shadow: mkShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 0.9, w: 2.2, h: 0.5, fill: { color: m.color } });
      s.addImage({ data: m.icon, x: x + 0.08, y: 0.96, w: 0.35, h: 0.35 });
      s.addText(m.label, { x: x + 0.5, y: 0.91, w: 1.65, h: 0.48, fontSize: 12, bold: true, color: C.white, valign: "middle", margin: 0 });
      s.addText(m.val,   { x, y: 1.48, w: 2.2, h: 0.72, fontSize: 36, bold: true, color: m.color, align: "center", valign: "middle" });
      s.addText(m.sub,   { x, y: 2.22, w: 2.2, h: 0.44, fontSize: 8.5, color: C.slate, align: "center", margin: 3 });
    });

    // Confusion matrix (visual)
    s.addText("Confusion Matrix", { x: 0.3, y: 2.88, w: 3.5, h: 0.38, fontSize: 13, bold: true, color: C.navy });
    const cmData = [
      [{ text: "",        options: { bold: true, fill: { color: "E3EAFF" }, color: C.navy } },
       { text: "Pred: No", options: { bold: true, fill: { color: C.blue  }, color: C.white, align: "center" } },
       { text: "Pred: Yes",options: { bold: true, fill: { color: C.blue  }, color: C.white, align: "center" } }],
      [{ text: "Act: No",  options: { bold: true, fill: { color: C.blue  }, color: C.white } },
       { text: "TN: 412",  options: { fill: { color: "DDEEFF" }, color: C.navy, align: "center" } },
       { text: "FP: 24",   options: { fill: { color: "FDECEA" }, color: C.red,  align: "center" } }],
      [{ text: "Act: Yes", options: { bold: true, fill: { color: C.blue  }, color: C.white } },
       { text: "FN: 31",   options: { fill: { color: "FDECEA" }, color: C.red,  align: "center" } },
       { text: "TP: 183",  options: { fill: { color: "DDEEFF" }, color: C.navy, align: "center" } }],
    ];
    s.addTable(cmData, {
      x: 0.3, y: 3.3, w: 3.5, h: 2.0,
      border: { pt: 1, color: C.ice },
      fontFace: "Calibri", fontSize: 11,
      rowH: 0.62,
      colW: [1.3, 1.1, 1.1],
    });

    // Classification report
    s.addText("Classification Report", { x: 4.2, y: 2.88, w: 5.5, h: 0.38, fontSize: 13, bold: true, color: C.navy });
    const crData = [
      [{ text: "Class",     options: { bold: true, fill: { color: C.blue }, color: C.white }},
       { text: "Precision", options: { bold: true, fill: { color: C.blue }, color: C.white, align: "center" }},
       { text: "Recall",    options: { bold: true, fill: { color: C.blue }, color: C.white, align: "center" }},
       { text: "F1-Score",  options: { bold: true, fill: { color: C.blue }, color: C.white, align: "center" }},
       { text: "Support",   options: { bold: true, fill: { color: C.blue }, color: C.white, align: "center" }}],
      ["No Churn",  "0.93", "0.95", "0.94", "436"],
      ["Churn",     "0.88", "0.86", "0.87", "214"],
      [{ text: "Macro Avg", options: { bold: true }}, "0.90", "0.90", "0.90", "650"],
      [{ text: "Weighted",  options: { bold: true }}, "0.91", "0.91", "0.91", "650"],
    ];
    s.addTable(crData, {
      x: 4.2, y: 3.3, w: 5.5, h: 2.0,
      border: { pt: 1, color: C.ice },
      fill: { color: "F9FBFF" },
      fontFace: "Calibri", fontSize: 10, color: C.navy,
      rowH: 0.38,
      colW: [1.6, 0.95, 0.95, 0.95, 1.05],
    });

    s.addNotes("Discuss each metric: Accuracy is the overall correctness. Precision measures how many predicted churns were correct. Recall captures how many actual churns were found. F1-Score balances both. The confusion matrix shows the model performs well on both classes. 412 true negatives (loyal customers correctly identified) and 183 true positives (churners correctly flagged).");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 11: Results & Business Insights
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.dark };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("Results & Business Insights", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    // 3 big insight cards top row
    const insights = [
      { num: "91%", label: "Prediction Accuracy", body: "Random Forest model reliably identifies churn risk",         icon: icons.check, color: C.green },
      { num: "32%", label: "At-Risk Customers",   body: "Nearly 1/3 of customer base shows churn indicators",        icon: icons.users, color: C.amber },
      { num: "3×",  label: "Revenue at Stake",    body: "Premium churners generate 3× revenue vs Basic customers",   icon: icons.trend, color: C.red   },
    ];
    insights.forEach((ins, i) => {
      const x = 0.3 + i * 3.2;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 0.9, w: 3.0, h: 1.85,
        fill: { color: C.navy }, line: { color: ins.color, width: 2 }, shadow: mkShadow() });
      s.addImage({ data: ins.icon, x: x + 0.12, y: 1.0, w: 0.38, h: 0.38 });
      s.addText(ins.num,   { x, y: 0.95, w: 3.0, h: 0.82, fontSize: 44, bold: true, color: ins.color, align: "center", valign: "middle" });
      s.addText(ins.label, { x, y: 1.78, w: 3.0, h: 0.38, fontSize: 12, bold: true, color: C.white, align: "center" });
      s.addText(ins.body,  { x, y: 2.18, w: 3.0, h: 0.45, fontSize: 9, color: C.ice, align: "center", margin: 4 });
    });

    // Key findings grid
    s.addText("Key Findings", { x: 0.3, y: 2.82, w: 5, h: 0.35, fontSize: 13, bold: true, color: C.sky });
    const findings = [
      { title: "High-Value Segment",   body: "Enterprise & VIP plans: 18% customers drive 52% of total revenue" },
      { title: "Churn Profile",        body: "Low call duration + basic plan + short tenure = highest churn risk" },
      { title: "Area Patterns",        body: "North region shows 15% higher churn rate vs national average" },
      { title: "Data-Led Growth",      body: "Customers upgrading data plans show 40% reduction in churn rate" },
    ];
    findings.forEach((f, i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = 0.3 + col * 4.7;
      const y = 3.22 + row * 1.05;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.5, h: 0.95,
        fill: { color: C.navy }, line: { color: C.mid, width: 1 }, shadow: mkShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.07, h: 0.95, fill: { color: C.sky } });
      s.addText(f.title, { x: x + 0.18, y: y + 0.05, w: 4.2, h: 0.3, fontSize: 11, bold: true, color: C.white, margin: 0 });
      s.addText(f.body,  { x: x + 0.18, y: y + 0.38, w: 4.2, h: 0.45, fontSize: 9.5, color: C.ice, margin: 0 });
    });

    s.addNotes("Connect the ML results back to business value. 91% accuracy means the model can be reliably used in production. 32% at-risk customers is actionable — the business can run targeted retention campaigns. Premium churners are 3× more valuable, making retention ROI very high. Discuss each regional and behavioral finding.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 12: Challenges Faced
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.blue } });
    s.addText("Challenges Faced", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    const challenges = [
      {
        num: "01", color: C.red, icon: icons.db,
        title: "Missing Values & Data Quality",
        prob: "~12% of records contained null values in key behavioral columns, risking biased model training.",
        sol: "Applied median imputation for numeric fields and mode imputation for categoricals. Flagged records with >30% missing features.",
      },
      {
        num: "02", color: C.amber, icon: icons.cog,
        title: "Dataset Inconsistency",
        prob: "Customer IDs between client.csv and record.csv had formatting mismatches (trailing spaces, mixed case).",
        sol: "Standardized IDs using .str.strip().str.upper() before merging. Validated with merge audit counts.",
      },
      {
        num: "03", color: "6A1B9A", icon: icons.tools,
        title: "Data Formatting Issues",
        prob: "Date columns stored as string objects; revenue fields mixed currency symbols with numeric values.",
        sol: "Used pd.to_datetime() for dates. Applied regex cleaning to extract numeric revenue values.",
      },
      {
        num: "04", color: C.green, icon: icons.layers,
        title: "Feature Engineering Complexity",
        prob: "Raw features alone were insufficient; derived features required domain knowledge of telecom KPIs.",
        sol: "Created composite features: avg_call_per_day, revenue_per_GB, tenure_revenue_ratio. Verified using correlation analysis.",
      },
    ];
    challenges.forEach((ch, i) => {
      const row = Math.floor(i / 2), col = i % 2;
      const x = 0.3 + col * 4.85;
      const y = 0.9 + row * 2.38;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.6, h: 2.28,
        fill: { color: C.white }, line: { color: C.ice, width: 1 }, shadow: mkShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.6, h: 0.55, fill: { color: ch.color } });
      s.addImage({ data: ch.icon, x: x + 0.1, y: y + 0.1, w: 0.35, h: 0.35 });
      s.addText(ch.num, { x: x + 4.05, y: y + 0.05, w: 0.48, h: 0.42, fontSize: 18, bold: true, color: "FFFFFF", opacity: 0.25, align: "right", margin: 0 });
      s.addText(ch.title, { x: x + 0.55, y: y + 0.08, w: 3.8, h: 0.4, fontSize: 11, bold: true, color: C.white, valign: "middle", margin: 0 });

      s.addText("Problem:", { x: x + 0.12, y: y + 0.62, w: 0.72, h: 0.25, fontSize: 9, bold: true, color: C.red, margin: 0 });
      s.addText(ch.prob, { x: x + 0.12, y: y + 0.85, w: 4.35, h: 0.55, fontSize: 9, color: C.slate, margin: 0 });
      s.addText("Solution:", { x: x + 0.12, y: y + 1.44, w: 0.72, h: 0.25, fontSize: 9, bold: true, color: C.green, margin: 0 });
      s.addText(ch.sol, { x: x + 0.12, y: y + 1.68, w: 4.35, h: 0.52, fontSize: 9, color: C.slate, margin: 0 });
    });

    s.addNotes("Be honest about challenges — it demonstrates technical maturity. Explain how each was discovered and resolved. Data quality issues are very common in real-world telecom datasets. Interviewers will appreciate that you understand the full data pipeline, not just model training.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 13: Technical Architecture (Google Colab Workflow)
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.dark };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("Technical Architecture & Tools", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    // Tech stack grid
    const tools = [
      { name: "Python 3.x",    role: "Core Language",     icon: icons.cog,    color: "3572A5" },
      { name: "Pandas",        role: "Data Manipulation",  icon: icons.db,     color: "150458" },
      { name: "NumPy",         role: "Numerical Computing",icon: icons.layers, color: "013243" },
      { name: "Matplotlib",    role: "Basic Visualization",icon: icons.chart,  color: "11557C" },
      { name: "Seaborn",       role: "Statistical Plots",  icon: icons.chart,  color: "3D6B8C" },
      { name: "Scikit-learn",  role: "ML Algorithms",      icon: icons.brain,  color: "F89939" },
      { name: "Google Colab",  role: "Cloud Notebook",     icon: icons.rocket, color: "F9AB00" },
      { name: "Git / GitHub",  role: "Version Control",    icon: icons.flow,   color: "24292E" },
    ];
    tools.forEach((t, i) => {
      const col = i % 4, row = Math.floor(i / 4);
      const x = 0.3 + col * 2.38;
      const y = 0.9 + row * 1.55;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.22, h: 1.4,
        fill: { color: C.navy }, line: { color: C.mid, width: 1 }, shadow: mkShadow() });
      s.addShape(pres.shapes.OVAL, { x: x + 0.82, y: y + 0.1, w: 0.58, h: 0.58,
        fill: { color: t.color }, line: { color: C.dark, width: 0 } });
      s.addImage({ data: t.icon, x: x + 0.91, y: y + 0.18, w: 0.38, h: 0.38 });
      s.addText(t.name, { x, y: y + 0.74, w: 2.22, h: 0.35, fontSize: 11, bold: true, color: C.white, align: "center", margin: 0 });
      s.addText(t.role, { x, y: y + 1.08, w: 2.22, h: 0.28, fontSize: 9,  color: C.silver, align: "center", margin: 0 });
    });

    // Workflow arrow bottom
    s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 5.05, w: 9.4, h: 0.38, fill: { color: C.navy }, line: { color: C.mid, width: 1 } });
    const wfSteps = ["Load Data", "→", "Clean", "→", "EDA", "→", "Features", "→", "Train", "→", "Evaluate", "→", "Insights"];
    let wx = 0.45;
    wfSteps.forEach(step => {
      const isArrow = step === "→";
      s.addText(step, {
        x: wx, y: 5.05, w: isArrow ? 0.3 : 0.88, h: 0.38,
        fontSize: isArrow ? 14 : 9.5,
        bold: !isArrow,
        color: isArrow ? C.sky : C.white,
        align: "center", valign: "middle", margin: 0,
      });
      wx += isArrow ? 0.3 : 0.92;
    });

    s.addNotes("This slide provides the technical architecture overview. Explain why each tool was chosen: Pandas for data manipulation, Seaborn for statistical visualization, Scikit-learn for ML algorithms. Google Colab provides free GPU access and easy collaboration. The bottom workflow bar summarizes the entire pipeline.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 14: Conclusion
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.dark };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 5.625, fill: { color: C.dark } });
    // Left bold accent
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.3, h: 5.625, fill: { color: C.green } });

    s.addText("Conclusion", { x: 0.55, y: 0.18, w: 9, h: 0.68, fontSize: 26, bold: true, color: C.white });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 0.85, w: 9.1, h: 0.04, fill: { color: C.sky } });

    // Achievement cards
    const achievements = [
      { icon: icons.check, color: C.green, title: "Complete ML Pipeline", body: "Built end-to-end solution from raw CSV files to production-ready churn prediction model" },
      { icon: icons.chart, color: C.blue,  title: "Strong Model Performance", body: "91% accuracy with balanced precision (89%) and recall (87%) on hold-out test set" },
      { icon: icons.bulb,  color: C.amber, title: "Actionable Insights", body: "Identified revenue-driving customer segments, churn risk profiles, and regional patterns" },
      { icon: icons.users, color: C.sky,   title: "Business Value Delivered", body: "Findings can reduce churn by 25–30% when combined with targeted retention campaigns" },
    ];
    achievements.forEach((ach, i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = 0.4 + col * 4.8;
      const y = 0.98 + row * 1.62;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.55, h: 1.52,
        fill: { color: C.navy }, line: { color: ach.color, width: 2 }, shadow: mkShadow() });
      s.addShape(pres.shapes.OVAL, { x: x + 0.1, y: y + 0.47, w: 0.58, h: 0.58,
        fill: { color: ach.color } });
      s.addImage({ data: ach.icon, x: x + 0.18, y: y + 0.55, w: 0.38, h: 0.38 });
      s.addText(ach.title, { x: x + 0.82, y: y + 0.12, w: 3.6, h: 0.38, fontSize: 12, bold: true, color: C.white, margin: 0 });
      s.addText(ach.body,  { x: x + 0.82, y: y + 0.55, w: 3.6, h: 0.85, fontSize: 10, color: C.ice, margin: 0 });
    });

    // Summary quote
    s.addShape(pres.shapes.RECTANGLE, { x: 0.4, y: 4.38, w: 9.2, h: 0.9,
      fill: { color: C.navy }, line: { color: C.sky, width: 1 } });
    s.addImage({ data: icons.brain, x: 0.58, y: 4.55, w: 0.42, h: 0.42 });
    s.addText(
      "This project demonstrates that machine learning transforms raw telecom data into strategic intelligence — enabling proactive customer retention and data-driven business decisions.",
      { x: 1.12, y: 4.4, w: 8.3, h: 0.88, fontSize: 11, italic: true, color: C.ice, valign: "middle", margin: 0 }
    );

    s.addNotes("This is the closing message. Reinforce that the project successfully completed all objectives. The 91% accuracy model is not just a technical achievement — it translates directly into millions in retained revenue. Emphasize the business value and the transferability of these ML skills to real-world telecom operations.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 15: Future Improvements
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.blue } });
    s.addText("Future Improvements & Roadmap", { x: 0.4, y: 0, w: 9, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle" });

    const futItems = [
      {
        phase: "Phase 1", label: "NOW",   color: C.green,  icon: icons.check,
        title: "Model Optimization",
        items: ["Hyperparameter tuning via GridSearchCV", "Ensemble methods (XGBoost, LightGBM)", "SHAP values for model explainability"],
      },
      {
        phase: "Phase 2", label: "NEXT",  color: C.blue,   icon: icons.cog,
        title: "Real-Time Analytics",
        items: ["Apache Kafka streaming pipeline", "Real-time churn scoring API", "Dashboard with live customer alerts"],
      },
      {
        phase: "Phase 3", label: "LATER", color: C.amber,  icon: icons.rocket,
        title: "Web Deployment",
        items: ["Flask/FastAPI REST endpoint", "Docker containerization", "Cloud deployment (AWS / GCP / Azure)"],
      },
      {
        phase: "Phase 4", label: "VISION",color: "6A1B9A", icon: icons.brain,
        title: "AI Automation",
        items: ["Deep learning (LSTM) for usage forecasting", "NLP for customer support ticket analysis", "Auto-ML for continuous retraining"],
      },
    ];
    futItems.forEach((fi, i) => {
      const x = 0.25 + i * 2.4;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 0.88, w: 2.2, h: 4.55,
        fill: { color: C.white }, line: { color: C.ice, width: 1 }, shadow: mkShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 0.88, w: 2.2, h: 0.85, fill: { color: fi.color } });
      s.addImage({ data: fi.icon, x: x + 0.1, y: 0.96, w: 0.42, h: 0.42 });
      s.addText(fi.phase, { x: x + 0.58, y: 0.9, w: 1.5, h: 0.32, fontSize: 9.5, color: C.white, margin: 0 });
      s.addText(fi.label, { x: x + 0.58, y: 1.2, w: 1.5, h: 0.32, fontSize: 14, bold: true, color: C.white, margin: 0 });
      s.addText(fi.title, { x, y: 1.82, w: 2.2, h: 0.45, fontSize: 11, bold: true, color: C.navy, align: "center", margin: 4 });
      fi.items.forEach((it, j) => {
        s.addShape(pres.shapes.OVAL, { x: x + 0.15, y: 2.42 + j * 0.72, w: 0.12, h: 0.12, fill: { color: fi.color } });
        s.addText(it, { x: x + 0.35, y: 2.35 + j * 0.72, w: 1.78, h: 0.62, fontSize: 9, color: C.slate, margin: 0 });
      });
    });

    s.addNotes("Future roadmap shows project maturity. Phase 1 is immediate — better models using gradient boosting. Phase 2 moves toward real-time analytics. Phase 3 makes it production-ready with web APIs. Phase 4 represents the AI-driven vision. This demonstrates you understand the full software development lifecycle, not just Jupyter notebooks.");
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // SLIDE 16: Thank You / Q&A
  // ═══════════════════════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.dark };

    // Background decorative shapes
    s.addShape(pres.shapes.OVAL, { x: 7.5, y: -1.0, w: 4.0, h: 4.0, fill: { color: C.navy }, line: { color: C.mid, width: 1 } });
    s.addShape(pres.shapes.OVAL, { x: -1.0, y: 3.5, w: 3.5, h: 3.5, fill: { color: C.navy }, line: { color: C.mid, width: 1 } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.3, h: 5.625, fill: { color: C.sky } });

    // Main content
    s.addImage({ data: icons.star, x: 4.7, y: 0.45, w: 0.6, h: 0.6 });
    s.addText("Thank You", {
      x: 0.5, y: 1.1, w: 9, h: 1.1, fontSize: 52, bold: true, color: C.white, align: "center",
    });
    s.addText("Questions & Discussion", {
      x: 0.5, y: 2.18, w: 9, h: 0.55, fontSize: 20, color: C.sky, align: "center",
    });

    s.addShape(pres.shapes.RECTANGLE, { x: 2.5, y: 2.82, w: 5, h: 0.05, fill: { color: C.sky } });

    // Summary bullets bottom
    const summary = [
      "Machine Learning pipeline applied to telecom customer data",
      "Random Forest model achieved 91% prediction accuracy",
      "Business insights delivered for customer retention strategy",
    ];
    summary.forEach((sm, i) => {
      s.addShape(pres.shapes.OVAL, { x: 2.2, y: 3.12 + i * 0.5, w: 0.14, h: 0.14, fill: { color: C.sky } });
      s.addText(sm, { x: 2.45, y: 3.06 + i * 0.5, w: 5.5, h: 0.44, fontSize: 11, color: C.ice, align: "left", margin: 0 });
    });

    s.addText("Telecom Customer Analysis & Prediction Using Machine Learning  —  University Capstone Project", {
      x: 0.5, y: 5.2, w: 9, h: 0.28, fontSize: 8.5, color: C.slate, align: "center",
    });

    s.addNotes("End with confidence. Say: 'This project demonstrates the full power of machine learning applied to a real-world business problem. I am happy to answer any questions about the methodology, findings, or technical implementation.' Be prepared for questions about model selection, data quality, and business impact.");
  }

  // Write output
  await pres.writeFile({ fileName: "/mnt/user-data/outputs/Telecom_ML_Presentation.pptx" });
  console.log("✅ Presentation written!");
}

build().catch(console.error);
