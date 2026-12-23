// Builds report.docx (IEEE-style structure, single column, 11 pt). Numbers come from report/tables.json
const fs = require("fs");
const path = require("path");
const D = require("docx");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, AlignmentType, WidthType,
  BorderStyle, ShadingType, Footer, PageNumber, TabStopType, HeadingLevel, PageBreak } = D;
const T = JSON.parse(fs.readFileSync(path.join(__dirname, "tables.json"), "utf8").replace(/\bNaN\b/g, "null"));
const RES = path.join(__dirname, "..", "results");
const FONT = "Times New Roman";
const W = 9026; // A4 content width in DXA (1" margins)

// ------------------------------------------------------------------ references (numbered by first citation)
const REFS = {
  abro26: 'Abro <i>et al.</i>, "An Optuna-optimized XGBoost framework for robust non-technical loss detection in smart grids," <i>Electronics</i>, vol. 15, no. 21, Art. no. 4898, 2026, doi: 10.3390/electronics15214898.',
  file26: 'S. G. File, "Machine learning-based electricity theft detection in smart grids using class imbalance handling and Shapley additive explanations (SHAP) explainability," <i>Ethiop. Int. J. Eng. Technol.</i>, 2026, doi: 10.59122/EIJET1063.',
  rahaman26: 'M. A. Rahaman and R. Mohamad Idris, "A stacking ensemble with Pareto optimization for scalable electricity theft detection via hybrid data repair and lightweight deployment," <i>Sci. Rep.</i>, 2026, doi: 10.1038/s41598-026-39693-z.',
  mehdary24: 'A. Mehdary, A. Chehri, A. Jakimi, and R. Saadane, "Hyperparameter optimization with genetic algorithms and XGBoost: A step forward in smart grid fraud detection," <i>Sensors</i>, vol. 24, no. 4, Art. no. 1230, 2024, doi: 10.3390/s24041230.',
  prusty24: 'S. Prusty, D. S. K. Nayak, M. Moharana, S. G. P. Prusty, M. Sahoo, and J. Rautaray, "Optimizing XGBoost for enhanced electrical theft detection: A fusion of particle swarm and Jaya optimization techniques," in <i>Proc. IEEE 4th Int. Conf. Sustain. Energy Future Electr. Transp. (SEFET)</i>, 2024, doi: 10.1109/SEFET61574.2024.10718192.',
  huang24: 'Huang <i>et al.</i>, "A novel electricity theft detection strategy based on dual-time feature fusion and deep learning methods," <i>Energies</i>, vol. 17, no. 2, Art. no. 275, 2024, doi: 10.3390/en17020275.',
  akbar26: 'M. A. Akbar, M. S. Iqbal, and S. B. Belhaouari, "Cheby-FENN: a Chebyshev-enhanced feature expansion neural network for electricity theft detection," <i>Sci. Rep.</i>, 2026, doi: 10.1038/s41598-026-72688-4.',
  alfaverh26: 'F. Alfaverh <i>et al.</i>, "Electricity theft detection from electricity and gas measurements using machine learning," <i>Energies</i>, vol. 19, no. 9, Art. no. 2045, 2026, doi: 10.3390/en19092045.',
  norouzi25: 'Norouzi <i>et al.</i>, "Electricity theft detection for traditional/low-rate meters using SMOTE and XGBoost," <i>Results Eng.</i>, 2025. [DOI to be confirmed against the published PDF.]',
  abro25: 'S. A. Abro <i>et al.</i>, "Non-technical loss detection in power distribution networks using machine learning," <i>Sci. Rep.</i>, 2025, doi: 10.1038/s41598-025-20048-z.',
  monteiro25: 'T. V. P. Monteiro <i>et al.</i>, "A hybrid machine learning framework for electricity fraud detection: Integrating isolation forest and XGBoost for real-world utility data," <i>Energies</i>, vol. 18, no. 23, Art. no. 6249, 2025, doi: 10.3390/en18236249.',
  radeef26: 'A. T. Radeef, S. Yussof, S. J. Mohammed, and M. A. Mahmoud, "CTGAN-ENN resampling for imbalanced electricity theft detection: Generalization and computational trade-offs," <i>Ingénierie des Systèmes d\'Information</i>, vol. 31, no. 5, pp. 1575–1587, 2026, doi: 10.18280/isi.310515.',
  iftikhar24: 'Iftikhar <i>et al.</i>, "Electricity theft detection in smart grid using machine learning," <i>Front. Energy Res.</i>, vol. 12, 2024, doi: 10.3389/fenrg.2024.1383090.',
  elshennawy25: 'N. M. Elshennawy, D. M. Ibrahim, and A. M. Gab Allah, "An efficient electricity theft detection based on deep learning," <i>Sci. Rep.</i>, 2025, doi: 10.1038/s41598-025-93140-z.',
  khalid24: 'A. Khalid, G. Mustafa, M. R. R. Rana, S. M. Alshahrani, and M. Alymani, "RNN-BiLSTM-CRF based amalgamated deep learning model for electricity theft detection to secure smart grids," <i>PeerJ Comput. Sci.</i>, 2024, doi: 10.7717/peerj-cs.1872.',
  ness25: 'S. Ness, "Hybrid KNN–LSTM framework for electricity theft detection in smart grids using SGCC smart-meter data," <i>IEEE Access</i>, 2025, doi: 10.1109/ACCESS.2025.3630123.',
  shen24: 'Y.-L. Shen, Q. Huang, and T. Jin, "Electricity theft detection based on multi-scale feature fusion parallel convolution model," in <i>Proc. 3rd Asia Power Electr. Technol. Conf. (APET)</i>, 2024, doi: 10.1109/APET63768.2024.10882723.',
  ammar25: 'Ammar <i>et al.</i>, "SATBlend: Stacked ensemble using AlexNet, ShuffleNet and temporal convolutional network (TCN) with LoRAS," <i>Alexandria Eng. J.</i>, 2025, doi: 10.1016/j.aej.2025.07.040.',
  le25: 'T.-D. Le, N. T. M. Duy, T. H. B. Huy, P. V. Phu, H. T. Doan, and D. Kim, "Advanced deep learning-based electricity theft detection in smart grids using multi-dimensional analysis with convolutional autoencoder and transformer," <i>Eng. Appl. Artif. Intell.</i>, vol. 157, Art. no. 111333, 2025, doi: 10.1016/j.engappai.2025.111333.',
  iqbal25: 'M. S. Iqbal, S. Munawar, M. Adnan, and S. E. G. Mohamed, "An efficient approach for electricity theft detection based on transfer learning in temporal sequence," <i>Results Eng.</i>, vol. 26, Art. no. 105125, 2025, doi: 10.1016/j.rineng.2025.105125.',
  wang24: 'J. Wang, Y. Si, Y. Zhu, K. Zhang, S. Yin, and B. Liu, "Cyberattack detection for electricity theft in smart grids via stacking ensemble GRU optimization algorithm using federated learning framework," <i>Int. J. Electr. Power Energy Syst.</i>, 2024, doi: 10.1016/j.ijepes.2024.109848.',
  wen25: 'H. Wen, X. Liu, B. Lei, M. Yang, X. Cheng, and Z. Chen, "A privacy-preserving heterogeneous federated learning framework with class imbalance learning for electricity theft detection," <i>Appl. Energy</i>, 2025, doi: 10.1016/j.apenergy.2024.124789.',
  kawoosa24: 'A. I. Kawoosa, D. Prashar, G. R. A. Raman, A. Bijalwan, M. A. Haq, M. Aleisa, and A. Alenizi, "Improving electricity theft detection using electricity information collection system and customers’ consumption patterns," <i>Energy Explor. Exploit.</i>, 2024, doi: 10.1177/01445987241255394.',
  kabir25: 'Kabir <i>et al.</i>, "Detecting electricity theft in smart grids using optimized machine learning," <i>Energy Reports</i>, 2025. [DOI to be confirmed against the published PDF.]',
  mbey24: 'C. F. Mbey, J. Bikai, F. G. Y. Souhe, V. J. F. Kakeu, and A. T. Boum, "Electricity theft detection in a smart grid using hybrid deep learning-based data analysis technique," 2024, doi: 10.1155/2024/6225510. [Journal name to be completed from the PDF.]',
  li26: 'J. Li, P. Tian, and S. Deng, "A joint framework for electricity theft detection and fine-grained anomaly localization," <i>Comput., Mater. Continua</i>, 2026, doi: 10.32604/cmc.2026.092427.',
  heera26: 'S. Heera and V. Haripriya, "Energy theft detection in smart grids using machine learning: A structured review and proposed hybrid framework," <i>IRE Journals</i>, vol. 9, no. 11, 2026, doi: 10.64388/IREV9I11-1717927.',
  zheng18: 'Z. Zheng, Y. Yang, X. Niu, H.-N. Dai, and Y. Zhou, "Wide and deep convolutional neural networks for electricity-theft detection to secure smart grids," <i>IEEE Trans. Ind. Informat.</i>, vol. 14, no. 4, pp. 1606–1615, Apr. 2018, doi: 10.1109/TII.2017.2785963.',
  chen16: 'T. Chen and C. Guestrin, "XGBoost: A scalable tree boosting system," in <i>Proc. 22nd ACM SIGKDD Int. Conf. Knowl. Discovery Data Mining</i>, 2016, pp. 785–794, doi: 10.1145/2939672.2939785.',
  cortes95: 'C. Cortes and V. Vapnik, "Support-vector networks," <i>Mach. Learn.</i>, vol. 20, no. 3, pp. 273–297, 1995, doi: 10.1007/BF00994018.',
  hochreiter97: 'S. Hochreiter and J. Schmidhuber, "Long short-term memory," <i>Neural Comput.</i>, vol. 9, no. 8, pp. 1735–1780, 1997, doi: 10.1162/neco.1997.9.8.1735.',
  chawla02: 'N. V. Chawla, K. W. Bowyer, L. O. Hall, and W. P. Kegelmeyer, "SMOTE: Synthetic minority over-sampling technique," <i>J. Artif. Intell. Res.</i>, vol. 16, pp. 321–357, 2002, doi: 10.1613/jair.953.',
  lundberg17: 'S. M. Lundberg and S.-I. Lee, "A unified approach to interpreting model predictions," in <i>Proc. Adv. Neural Inf. Process. Syst. (NeurIPS)</i>, vol. 30, 2017.',
};
const order = [];
function cite(keys) {
  const nums = keys.split(",").map(k => {
    k = k.trim();
    if (!REFS[k]) throw new Error("unknown ref " + k);
    let i = order.indexOf(k);
    if (i < 0) { order.push(k); i = order.length - 1; }
    return i + 1;
  });
  return nums.map(n => `[${n}]`).join(", ");
}

// ------------------------------------------------------------------ text helpers
function runs(text, opts = {}) {
  // supports {key,key} citations, **bold**, //italic//, <i>..</i>
  const parts = text.split(/(\{[a-z][a-z0-9_, ]*\}|\*\*[^*]+\*\*|\/\/[^/]+\/\/|<i>[^<]+<\/i>)/g).filter(s => s !== "");
  return parts.map(p => {
    if (p.startsWith("{")) return new TextRun({ text: cite(p.slice(1, -1)), font: FONT, size: opts.size || 22 });
    if (p.startsWith("**")) return new TextRun({ text: p.slice(2, -2), bold: true, font: FONT, size: opts.size || 22 });
    if (p.startsWith("//")) return new TextRun({ text: p.slice(2, -2), italics: true, font: FONT, size: opts.size || 22 });
    if (p.startsWith("<i>")) return new TextRun({ text: p.slice(3, -4), italics: true, font: FONT, size: opts.size || 22 });
    return new TextRun({ text: p, font: FONT, size: opts.size || 22, bold: opts.bold, italics: opts.italics });
  });
}
const P = (text, o = {}) => new Paragraph({ children: runs(text, o), alignment: o.align || AlignmentType.JUSTIFIED, spacing: { after: o.after ?? 100, line: 252 }, indent: o.indent, keepNext: o.keepNext });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t, font: FONT, size: 22, bold: true, allCaps: true })], alignment: AlignmentType.CENTER, spacing: { before: 240, after: 100 }, keepNext: true });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t, font: FONT, size: 22, italics: true, bold: true })], spacing: { before: 140, after: 60 }, keepNext: true });
const bullet = (t) => new Paragraph({ children: runs(t), numbering: { reference: "bul", level: 0 }, alignment: AlignmentType.JUSTIFIED, spacing: { after: 50, line: 252 } });
let eqN = 0;
const EQ = (t) => { eqN++; return new Paragraph({ children: [new TextRun({ text: "\t" + t + "\t(" + eqN + ")", font: FONT, size: 22, italics: true })], tabStops: [{ type: TabStopType.CENTER, position: W / 2 }, { type: TabStopType.RIGHT, position: W }], spacing: { before: 60, after: 100 } }); };
const code = (lines) => lines.map(l => new Paragraph({ children: [new TextRun({ text: l, font: "Courier New", size: 18 })], spacing: { after: 0 }, indent: { left: 240 } }));

const ROMAN = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII", "XIV", "XV", "XVI", "XVII", "XVIII"];
let tabN = 0, figN = 0;
function tcap(t) { tabN++; return new Paragraph({ children: [new TextRun({ text: `TABLE ${ROMAN[tabN - 1]}`, font: FONT, size: 18, bold: true }), new TextRun({ text: " " + t, font: FONT, size: 18, smallCaps: false })], alignment: AlignmentType.CENTER, spacing: { before: 120, after: 60 }, keepNext: true }); }
function fcap(t) { figN++; return new Paragraph({ children: [new TextRun({ text: `Fig. ${figN}. `, font: FONT, size: 18, bold: true }), new TextRun({ text: t, font: FONT, size: 18 })], alignment: AlignmentType.CENTER, spacing: { before: 40, after: 140 } }); }
function pngSize(buf) { return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) }; }
function fig(file, widthPx, caption) {
  const buf = fs.readFileSync(path.join(RES, file));
  const s = pngSize(buf);
  return [new Paragraph({ children: [new ImageRun({ type: "png", data: buf, transformation: { width: widthPx, height: Math.round(widthPx * s.h / s.w) }, altText: { title: caption, description: caption, name: file } })], alignment: AlignmentType.CENTER, spacing: { before: 80, after: 20 }, keepNext: true }), fcap(caption)];
}
const border = { style: BorderStyle.SINGLE, size: 4, color: "808080" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(headers, rows, widths, o = {}) {
  const fs_ = o.size || 17;
  const tot = widths.reduce((a, b) => a + b, 0);
  const mk = (txt, w, hdr, bold) => new TableCell({
    width: { size: w, type: WidthType.DXA }, borders, margins: { top: 30, bottom: 30, left: 60, right: 60 },
    shading: hdr ? { fill: "E7E6E6", type: ShadingType.CLEAR, color: "auto" } : undefined,
    children: String(txt).split("\n").map(line => new Paragraph({ children: runs(line, { size: fs_, bold: hdr || bold }), alignment: o.left ? AlignmentType.LEFT : (hdr ? AlignmentType.CENTER : AlignmentType.LEFT), spacing: { after: 0 } }))
  });
  return new Table({
    width: { size: tot, type: WidthType.DXA }, columnWidths: widths, alignment: AlignmentType.CENTER,
    rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => mk(h, widths[i], true)) }),
      ...rows.map(r => new TableRow({ cantSplit: true, children: r.map((c, i) => mk(c, widths[i], false, o.boldRow && o.boldRow(r))) }))]
  });
}
const sp = () => new Paragraph({ children: [], spacing: { after: 60 } });
const f3 = x => (+x).toFixed(3);

// ------------------------------------------------------------------ content
const E = T.eda;
const body = [];
const push = (...x) => x.flat().forEach(e => { body.push(e); if (e instanceof Table) body.push(new Paragraph({ children: [], spacing: { after: 80 } })); });

// Title block
push(new Paragraph({ children: [new TextRun({ text: "Gap-Aware, Cost-Optimised Gradient Boosting for Electricity Theft Detection on SGCC Smart-Meter Data: A Leakage-Free Machine-Learning Study", font: FONT, size: 34, bold: true })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 120 } }));
push(new Paragraph({ children: [new TextRun({ text: "Group 2: Aima, Fatima, Hafsa and Midhat", font: FONT, size: 22 })], alignment: AlignmentType.CENTER, spacing: { after: 20 } }));
push(new Paragraph({ children: [new TextRun({ text: "Department of Electrical Engineering, Pakistan Navy Engineering College (PNEC), NUST, Karachi, Pakistan", font: FONT, size: 20, italics: true })], alignment: AlignmentType.CENTER, spacing: { after: 20 } }));
push(new Paragraph({ children: [new TextRun({ text: "Machine Learning – Complex Engineering Problem (CEP), December 2026", font: FONT, size: 20, italics: true })], alignment: AlignmentType.CENTER, spacing: { after: 160 } }));

// Abstract
push(new Paragraph({ children: [new TextRun({ text: "Abstract—", font: FONT, size: 20, bold: true, italics: true }), new TextRun({ font: FONT, size: 20, bold: true, text: "Electricity theft inflates non-technical losses and forces a utility to trade the cost of inspecting innocent customers against revenue lost to undetected thieves. Using the SGCC smart-meter data set (42,372 customers, 1,034 days, 8.5% theft, 25.6% of readings missing), we formulate theft detection as cost-sensitive classification and evaluate it under a leakage-free protocol: customer-level stratified splits, per-customer preprocessing, thresholds chosen on validation data only, and five repeated runs. We compare a logistic-regression baseline with three model families (XGBoost, an RBF-SVM and an LSTM) and propose Gap-XGB, a gradient-boosted model that adds three meter-gap features (missing fraction, longest gap, number of gap blocks) to 42 consumption features and selects its decision threshold by minimising inspection cost plus lost revenue. Gap-XGB reaches a PR-AUC of 0.418 ± 0.021, against 0.355 ± 0.020 for plain XGBoost and 0.275 ± 0.012 for the baseline, and lowers expected cost per customer by 48% relative to the best trivial policy at an assumed 10:1 cost ratio (paired t-test, p < 0.001). Part of this gain depends on missingness patterns: when extra readings are removed from the test data, Gap-XGB falls below plain XGBoost. Absolute scores are far below the 95–99% often reported on SGCC; several reviewed studies resample before splitting or do not report test prevalence, which may explain part of that difference. The study cautions against reading SGCC missingness as a causal theft signal without field validation." })], alignment: AlignmentType.JUSTIFIED, spacing: { after: 80 }, indent: { left: 360, right: 360 } }));
push(new Paragraph({ children: [new TextRun({ text: "Index Terms—", font: FONT, size: 20, bold: true, italics: true }), new TextRun({ text: "electricity theft detection, non-technical losses, smart meters, XGBoost, cost-sensitive learning, class imbalance, missing data.", font: FONT, size: 20, bold: true })], alignment: AlignmentType.JUSTIFIED, spacing: { after: 120 }, indent: { left: 360, right: 360 } }));

// ---------------- I. Problem statement
push(H1("I. Problem Statement"));
push(H2("A. Context and importance"));
push(P("Distribution utilities lose revenue to non-technical losses (NTL): energy that is delivered but never billed because of meter tampering, bypassing or fraud. Smart meters make daily consumption available for every customer, so theft can in principle be spotted from the shape of the consumption series instead of by random field audits. Detection is hard in practice, because genuine thieves are rare, readings are often missing, and every on-site inspection costs money and goodwill {abro25}."));
push(H2("B. Engineering objective, stakeholders and constraints"));
push(P("**Objective.** Rank customers by theft risk and choose an inspection rule that minimises the utility’s expected cost per customer, where the cost is the sum of inspection visits to honest customers and revenue lost to thieves who are not inspected. **Stakeholders.** The utility (revenue), inspection crews (limited capacity), honest customers (risk of being wrongly accused), and the regulator (fair billing and data protection). **Constraints.** Only daily kWh per customer is available; about a quarter of readings are missing; labels exist for one period only; and the inspection budget is limited."));
push(H2("C. Conflicting requirements and ML task type"));
push(P("Three requirements conflict. (i) Catching more thieves (recall) means inspecting more innocent customers (precision falls). (ii) Missing readings hide signal, but dropping customers with gaps discards exactly the customers a utility struggles to monitor. (iii) Highly accurate deep models are attractive, yet a utility needs small, fast and explainable models. We therefore treat the task as //binary classification with a cost-sensitive decision rule//: the model produces a risk score and the decision threshold is chosen from explicit costs. Accuracy is a poor yardstick when 91.5% of customers are honest, so success is defined in engineering terms: expected cost per customer, PR-AUC, and recall and precision at the chosen operating point."));
push(H2("D. Why a data-driven approach, and research questions"));
push(P("Hand-written rules (for example “flag a sudden 40% drop”) cannot combine dozens of weak signals such as level, trend, weekly rhythm, seasonality and meter gaps, so a learned model is appropriate. The study answers four research questions:"));
push(bullet("**RQ1.** How do a linear baseline and three model families (tree ensemble, kernel, recurrent network) compare under a leakage-free protocol at natural class prevalence?"));
push(bullet("**RQ2.** Do three meter-gap features add predictive value beyond consumption features?"));
push(bullet("**RQ3.** How much cost does a validation-selected, cost-optimal threshold save compared with a default threshold?"));
push(bullet("**RQ4.** How robust are the models to noise, extra missing readings, meter outages and a level shift?"));

// ---------------- II. Literature review
push(H1("II. Literature Review"));
push(H2("A. Scope"));
push(P("We reviewed 27 papers published between 2024 and 2026: {abro26, huang24, iftikhar24, wen25, iqbal25, kabir25, norouzi25, ammar25, elshennawy25, khalid24, abro25, kawoosa24, mehdary24, alfaverh26, rahaman26, ness25, wang24, mbey24, file26, heera26, li26, shen24, prusty24, akbar26, le25, monteiro25, radeef26}. All are journal or conference papers (no preprints), 25 of them in established journals or IEEE conferences. Table I lists each study’s data, method, reported result and the main concern we noted when reading it. Reported scores are quoted as published; they are not comparable with one another because splits, class mixes and labels differ."));
const litRows = [
  ["abro26", "SGCC", "Optuna-tuned XGBoost; kNN imputation; ADASYN on training folds", "Acc 96.6%, F1 96.7%", "Reported precision and recall imply ~99.4% accuracy, not 96.6%; unexplained"],
  ["huang24", "SGCC", "Daily + weekly dual-branch neural network", "F1 0.948, AUC 0.986", "Test class counts and sampling order not reported"],
  ["iftikhar24", "Chinese residential data; simulated theft", "MLP + GRU; k-means SMOTE", "Acc 93.3%, F1 94% (90/10 split)", "Unclear whether synthetic samples reached the test set"],
  ["wen25", "Irish CER; synthetic theft", "Federated CNN-LSTM, prototype learning, encryption", "F-beta 73.6%, MCC 52.0%", "Synthetic theft; not SGCC"],
  ["iqbal25", "SGCC; 12 synthetic manipulations", "Transfer-learning BiGRU-BiLSTM", "F1 0.84, AUC 0.91", "Synthetic theft; false positives unresolved; inconsistent figures"],
  ["kabir25", "PRECON + 321-instance SGCC subset", "Decision-tree-guided random forest", "Acc 0.99", "Synthetic samples in test set; inconsistent class description"],
  ["norouzi25", "Low-rate-meter utility; 119,131 customers; inspected labels", "SMOTE + XGBoost", "Theft P 0.982, R 0.905, F1 0.942", "One region; test 2.5% theft so accuracy is misleading; no ablation"],
  ["ammar25", "SGCC + PRECON", "Stacked AlexNet/ShuffleNet + TCN; LoRAS", "Acc 0.92, AUC 0.97", "Oversampling appears to precede the split; no tree baseline"],
  ["elshennawy25", "SGCC", "CNN and LSTM; LoRAS", "LSTM acc 97.0%, F1 97.1%", "Leakage if oversampling precedes split; abstract/table F1 differ"],
  ["khalid24", "SGCC, Mendeley, AUSGRID", "RNN-BiLSTM-CRF; SMOTE", "Acc 93.1%, F 86.6%", "Authors report poor results on imbalanced data; overfitting"],
  ["abro25", "MEPCO (Pakistan), 2,762 customers, monthly", "Random forest with six resamplers", "Acc 98.0%, F1 98.0%", "Small data set; resampling order to be confirmed"],
  ["kawoosa24", "SGCC + KPDCL", "K-means + LSTM + XGBoost (K-MLX); synthetic attacks", "F1 0.96, PR-AUC 0.94", "Evaluation relies on synthetic attacks"],
  ["mehdary24", "SGCC", "XGBoost tuned by genetic algorithm", "Acc 0.978, AUROC 0.96", "Single data set; GA run-to-run variance unstudied"],
  ["alfaverh26", "OEDI electricity + gas; synthetic labels", "Tree ensembles, SMOTE, ReliefF", "Acc >95%, AUC ~0.99", "Synthetic theft labels"],
  ["rahaman26", "SGCC", "Stacking (NGBoost, CatBoost, LightGBM, XGBoost); NSGA-II", "F1 94.5%, AUC 98.7%", "Single regional data set; no test on resource-constrained hardware"],
  ["ness25", "SGCC", "KNN/tree/LR features into LSTM; SMOTE", "Acc 81.3% (best hybrid)", "SMOTE applied before the split; inconsistent tables"],
  ["wang24", "SGCC; 9 simulated patterns", "Federated stacked GRU", "Acc 95.0%, AUC 97.1%", "Synthetic theft; feature selection before the split"],
  ["mbey24", "Cameroon; 1,000 customers", "SVM tuned by PSO", "AUC 0.989 but recall 25–49%", "No imbalance handling; F1 only 19–29%"],
  ["file26", "SGCC (31,188 after filtering)", "LR, RF, RBF-SVM, XGBoost; SHAP", "Best F1 25.9% (LR+SMOTE)", "Drops 11,184 high-missing customers; PR-AUC not reported"],
  ["heera26", "SGCC", "Structured review + proposed hybrid framework", "No experiments", "Framework not validated"],
  ["li26", "Irish CER, London LCL", "Multi-task TCN with day-level localisation", "F1 0.835, AUPRC 0.906 (CER)", "Synthetic attacks; not SGCC"],
  ["shen24", "SGCC", "Parallel CNN-SENet + multi-scale convolution", "Acc 90%, F1 89%, AUC 0.95", "Single data set; recall 84%"],
  ["prusty24", "SGCC", "XGBoost + PSO / Jaya; LoRAS", "F1 0.955, AUC 0.967", "Inconsistent data size and confusion matrix"],
  ["akbar26", "SGCC + OEDI", "Chebyshev feature-expansion network", "F1 96.9%, PR-AUC 98.8%", "OEDI labels simulated; parameter count inconsistent"],
  ["le25", "SGCC", "Convolutional autoencoder + Transformer; K-means SMOTE", "F1 0.9918", "Read from abstract only; single data set"],
  ["monteiro25", "Real Peruvian utility labels", "Isolation Forest score + XGBoost; SMOTETomek", "AUC 0.999; customer-level P 0.68, R 0.91", "Temporal split collapsed (F1 0.01, AUC 0.51)"],
  ["radeef26", "SGCC", "CTGAN + ENN resampling; XGBoost, LightGBM, RF, ANN", "XGB AUC 0.908, PR-AUC 0.653, F1 0.543", "Single-run values; CNN-attention failed (AUC 0.37)"],
];

push(H2("B. Tree ensembles and boosted trees"));
push(P("Gradient-boosted trees are the most common classical choice. Abro //et al.// tune XGBoost with Optuna, fill gaps by k-nearest-neighbour imputation and oversample with ADASYN inside training folds {abro26}; Mehdary //et al.// tune eleven XGBoost parameters with a genetic algorithm {mehdary24}; and Prusty //et al.// compare particle-swarm and Jaya optimisation {prusty24}. Norouzi //et al.// apply SMOTE and XGBoost to a low-rate-meter utility with field-inspected labels, which is rare and valuable, but test prevalence is only 2.5% and no ablation is given {norouzi25}. Rahaman and Idris stack four boosters and optimise the stack with NSGA-II {rahaman26}; Monteiro //et al.// feed an Isolation-Forest anomaly score into XGBoost on real Peruvian data {monteiro25}; and Radeef //et al.// combine CTGAN synthesis with edited nearest neighbours {radeef26}. File keeps the natural 7.7% prevalence on SGCC and reports a best theft F1 of only 25.9% {file26}, while Monteiro //et al.// find that a temporal split collapses their F1 to 0.01 {monteiro25}. Most other boosted-tree papers report F1 above 0.9, which we do not reproduce; several of them leave test prevalence, sampling order or internal numbers unexplained."));
push(H2("C. Deep sequence models and hybrids"));
push(P("Deep models learn features from the raw series. Huang //et al.// fuse daily and weekly branches {huang24}; Iftikhar //et al.// combine an MLP and a GRU {iftikhar24}; Elshennawy //et al.// report 97% accuracy for an LSTM after LoRAS oversampling {elshennawy25}; Khalid //et al.// use RNN-BiLSTM-CRF across three data sets {khalid24}; Ness hybridises KNN with LSTM {ness25}; Shen //et al.// use parallel multi-scale convolutions with SENet {shen24}; Ammar //et al.// stack AlexNet, ShuffleNet and a TCN {ammar25}; Akbar //et al.// expand inputs with Chebyshev polynomials {akbar26}; Le //et al.// pair a convolutional autoencoder with a Transformer {le25}; and Iqbal //et al.// transfer a BiGRU-BiLSTM across domains {iqbal25}. Their headline scores are high, but several oversample before splitting {ammar25, elshennawy25, ness25}, and Mbey //et al.// show the opposite problem: an AUC of 0.989 with recall of only 25–49% when imbalance is ignored {mbey24}."));
push(H2("D. Imbalance handling and missing-data repair"));
push(P("Imbalance is handled by SMOTE variants {abro25, khalid24, norouzi25}, ADASYN {abro26}, LoRAS {ammar25, elshennawy25, prusty24}, CTGAN {radeef26}, or class weights {file26}. Missing readings are mostly treated as a nuisance: neighbour interpolation {mehdary24, shen24}, kNN imputation {abro26}, LSTM-based repair with removal of customers above 70% missingness {wang24}, a hybrid repair pipeline with a 30% missingness threshold {rahaman26}, or removal of the 11,184 SGCC customers with more than 50% missing readings {file26}. None of the reviewed papers evaluates the //pattern// of missingness (how much, how long, how fragmented) as an input, nor tests how a model behaves when additional readings disappear."));
push(H2("E. Synthetic theft, privacy and other settings"));
push(P("Many studies cannot use real theft labels and inject synthetic attacks into honest profiles {wen25, kawoosa24, kabir25, wang24, li26, alfaverh26, iqbal25}. This makes results easier to obtain but may not reflect real thieves; SGCC, with real inspected labels, is therefore valuable. Federated variants add privacy {wen25, wang24}, Li //et al.// localise theft to individual days {li26}, and Heera and Haripriya propose, but do not test, a hybrid framework {heera26}."));
push(tcap("SUMMARY OF THE 27 REVIEWED STUDIES (REPORTED RESULTS AS PUBLISHED)"));
push(table(["Ref.", "Data", "Method", "Reported result", "Main concern"],
  litRows.map(r => [cite(r[0]), r[1], r[2], r[3], r[4]]), [520, 1650, 2500, 1700, 2656], { size: 15 }));
push(H2("F. Research gap"));
push(P("Reading the 27 papers together shows four gaps. **(G1) Evaluation integrity:** many studies rebalance before splitting, or do not report test prevalence, so scores of 95–99% are not comparable with detection at natural prevalence. **(G2) No cost view:** almost all report accuracy or F1, and none ties the decision threshold to an explicit inspection-versus-revenue cost. **(G3) Missingness as nuisance:** gaps are filled or the affected customers dropped, but the gap structure itself is never tested as a signal or stress-tested. **(G4) Thin statistics:** repeated runs, significance tests, robustness checks and resource profiles are rarely reported together. This work addresses G1–G4 with a single leakage-free, cost-based protocol and a gap-aware model."));

// ---------------- III. Data
push(H1("III. Data, Preprocessing and Feature Engineering"));
push(H2("A. Data set"));
push(P(`We use the State Grid Corporation of China (SGCC) data set {zheng18}: daily consumption of ${E.customers.toLocaleString()} customers from ${E.start} to ${E.end}. The accompanying README states 1,035 days, but the file holds ${E.days} date columns, so we use ${E.days}. Labels (theft = 1) come from the utility’s inspections: ${E.theft.toLocaleString()} customers (${(E.theft_rate * 100).toFixed(2)}%) are thieves and ${E.normal.toLocaleString()} are honest, an imbalance of ${E.imbalance_ratio.toFixed(1)}:1.`));
push(tcap("SGCC DATA SET: SIZE, BALANCE, MISSING READINGS AND NOISE"));
push(table(["Property", "Value"], [
  ["Customers / days", `${E.customers.toLocaleString()} / ${E.days} (${E.start} to ${E.end})`],
  ["Theft / honest customers", `${E.theft.toLocaleString()} / ${E.normal.toLocaleString()} (${(E.theft_rate * 100).toFixed(2)}% theft)`],
  ["Readings missing (NaN)", `${E.readings_nan_pct.toFixed(1)}% of ${E.readings_total.toLocaleString()} readings`],
  ["Customers with >50% of days missing", E.customers_gt50pct_missing.toLocaleString()],
  ["Customers with no reading at all", `${E.customers_all_nan} (${(E.customers_all_nan_theft_rate * 100).toFixed(0)}% labelled theft)`],
  ["Missing fraction, median (mean): honest", `${(E.missing_frac_median_normal * 100).toFixed(1)}% (${(E.missing_frac_mean_normal * 100).toFixed(1)}%)`],
  ["Missing fraction, median (mean): theft", `${(E.missing_frac_median_theft * 100).toFixed(1)}% (${(E.missing_frac_mean_theft * 100).toFixed(1)}%)`],
  ["Exact-zero readings", `${E.zero_readings_pct.toFixed(1)}%`],
  ["Negative readings", String(E.negative_readings)],
  ["Largest single reading", `${Math.round(E.max_raw_reading).toLocaleString()} kWh (extreme outlier)`],
  ["Readings above customer mean + 3 SD", `${E.outliers_gt_mean_plus_3sd_pct.toFixed(2)}%`],
], [4200, 4826], { left: true, size: 18 }));
push(...fig("fig_eda_balance_missing.png", 560, "(a) Class balance, (b) fraction of missing days per customer by class, (c) fraction of customers missing on each day."));
push(P("Two features of the data matter for the rest of the study. First, one reading in four is missing, and theft customers are missing more often (median 21.4% of days versus 9.3%), so missingness may carry information but may also reflect how the utility collected the data. Second, readings are heavy-tailed (the largest is 800,003 kWh), so raw means are dominated by a few spikes and robust statistics are needed."));
push(...fig("fig_eda_profiles.png", 560, "(a) Monthly mean consumption by class (imputed, 95% interval of the mean); (b) example daily series."));
push(H2("B. Sampling and splits"));
push(P("A stratified 20% of customers (8,475 customers, 723 theft; fixed seed) forms a //tuning partition// used only to choose hyper-parameters (Section IV). The remaining 33,897 customers are split, for each of five seeds (0–4), into stratified 60/20/20 train/validation/test sets: 20,338 training customers (1,735 theft), 6,779 validation customers and 6,780 test customers (579 theft, 8.54%). Every customer appears in exactly one partition, so no customer’s series leaks across sets. Validation and test sets keep the natural class mix."));
push(H2("C. Preprocessing and justification"));
push(bullet("**Missing readings:** linear interpolation within the customer’s own series, then forward/back-fill; customers with no readings are set to zero. Daily consumption is strongly autocorrelated, so interpolation is a reasonable repair, and because it uses only the customer’s own row it cannot leak information between customers. Zero-fill gives statistically similar cost (Section VII-D)."));
push(bullet("**Outliers:** each series is capped at its own mean + 3 SD (0.89% of readings), which limits the effect of spikes such as the 800,003 kWh reading while keeping genuine high consumers."));
push(bullet("**Customers kept:** no customer is dropped, because removing the 11,184 customers with more than 50% missing readings would remove exactly the cases a utility finds hard to monitor and would inflate scores."));
push(bullet("**Scaling:** standardisation (logistic regression, SVM) is fitted on the training split inside each model pipeline; the LSTM uses log(1+x) and training-set mean/SD. Trees need no scaling."));
push(bullet("**Imbalance:** class weights in the model, plus cost-optimal thresholding. SMOTE {chawla02}, fitted on training data only, is tested as an ablation. Validation and test sets are never resampled."));
push(H2("D. Feature engineering"));
push(P("We extract 42 consumption features in five physically motivated groups and 3 gap features (Table III). Each is computed from one customer’s own series, so feature extraction needs no fitting and cannot leak. The LSTM instead learns directly from the series, folded into 147 weeks × 7 days."));
push(tcap("FEATURE GROUPS AND THEIR MOTIVATION"));
push(table(["Group (n)", "Features", "Why it could reveal theft"], [
  ["stats (18)", "mean, SD, CV, percentiles, peak/mean, skewness, kurtosis, zero and low-load fractions, mean absolute daily change, longest zero run", "Bypassing a meter lowers recorded level and makes it irregular; zero runs suggest disconnection"],
  ["trend (8)", "slope of monthly means, last-3 vs first-3 months, last 90 days vs overall, largest month-to-month drop and jump", "Theft often starts as a step change in consumption"],
  ["weekly (9)", "relative mean for each weekday, weekend/weekday ratio, weekday spread", "Occupancy rhythm; tampered series lose weekly structure"],
  ["season (3)", "seasonal strength, summer/winter ratio, peak month", "Heating/cooling load makes honest profiles seasonal"],
  ["fft (4)", "energy fractions in low-frequency, annual, weekly and high-frequency bands", "Compact description of periodic structure"],
  ["gap (3)", "fraction of days missing, longest gap (fraction of period), number of gap blocks", "Communication faults or tampering may leave gaps; computed from raw data before imputation"],
], [1250, 4000, 3776], { left: true, size: 17 }));

// ---------------- IV. Methods
push(H1("IV. Methods Applied"));
push(P("All models use the same splits, thresholds rule and metrics. Hyper-parameters were chosen on the disjoint tuning partition (70/30 train/validation) by validation PR-AUC, a threshold-free criterion. The decision rule is common to all models: with C_FP the cost of inspecting an honest customer and C_FN the cost of missing a thief,"));
push(EQ("C(τ) = C_FP · FP(τ) + C_FN · FN(τ),   τ* = argmin_τ C(τ) on validation data"));
push(P("We assume C_FP = 1 unit (one inspection visit) and C_FN = 10 units (unbilled energy plus delayed recovery); ratios of 5 and 20 are used as sensitivity checks. These values are assumptions to be replaced by utility figures."));
push(H2("A. Baseline: logistic regression"));
push(P("**Principle.** P(y=1|x) = σ(wᵀx + b), trained by minimising class-weighted log-loss with L2 penalty. **Why.** A transparent, fast linear reference on the 42 consumption features. **Tuning.** Inverse regularisation C ∈ {0.01, 0.1, 1, 10} → 0.1; balanced class weights. **Cost.** Training 0.1 s, model size about 2 KB."));
push(H2("B. Method 1 (tree ensemble): XGBoost"));
push(P("**Principle.** XGBoost {chen16} builds an additive model ŷ = Σ_k f_k(x) of regression trees by minimising"));
push(EQ("L = Σ_i ℓ(y_i, ŷ_i) + Σ_k [γ T_k + ½ λ ‖w_k‖²]"));
push(P("where T_k is the number of leaves and w_k the leaf weights. **Why.** Trees handle skewed, heavy-tailed, mixed-scale features without scaling and capture interactions between level, trend and seasonality. **Tuning.** Twenty random configurations over depth {3,4,5,6,8}, learning rate {0.03,0.05,0.1}, subsample, column sample, min child weight, λ and positive-class weight; best: depth 5, learning rate 0.03, subsample 0.7, column sample 0.9, min child weight 3, λ = 1, weight 1. Up to 600 trees with early stopping (30 rounds on validation PR-AUC). **Cost.** Training 2.0 s, 276 KB."));
push(H2("C. Method 2 (kernel model): RBF-SVM"));
push(P("**Principle.** The soft-margin SVM {cortes95} with kernel K(x,x′) = exp(−γ‖x−x′‖²) solves"));
push(EQ("min ½‖w‖² + C Σ_i ξ_i   s.t.  y_i(wᵀφ(x_i) + b) ≥ 1 − ξ_i"));
push(P("**Why.** It is the classical non-linear alternative and a frequent SGCC benchmark; the signed distance to the margin is used as the score. **Tuning.** Grid C ∈ {1,10,100} × γ ∈ {0.003, 0.01, 0.03} → C = 10, γ = 0.003, balanced class weights. **Cost.** Training 22.5 s, 2.3 MB; inference is about 200 times slower than XGBoost."));
push(H2("D. Method 3 (neural network): LSTM"));
push(P("**Principle.** An LSTM {hochreiter97} reads 147 weekly steps of 7 daily log-consumption values; gates i_t, f_t, o_t update the cell state c_t = f_t ⊙ c_{t−1} + i_t ⊙ tanh(W_c[x_t, h_{t−1}]), and the final hidden state feeds a sigmoid output trained with class-weighted cross-entropy. **Why.** It learns temporal patterns without hand-crafted features. **Tuning.** Hidden size {32, 64} × learning rate {0.001, 0.003} → 32 and 0.003; Adam, batch 256, up to 15 epochs with early stopping (patience 4) on validation PR-AUC. **Cost.** Training 40 s, 24 KB. The grid is small, so the LSTM result reflects modest tuning rather than a limit of recurrent networks."));
push(tcap("RESOURCE PROFILE (MEAN ± SD OVER 5 RUNS; 2 CPU CORES)"));
push(table(T.res.cols, T.res.rows, [1900, 1800, 2300, 1500, 1526], { size: 17 }));
push(P(`Feature extraction for the 45 features takes ${T.meta.feature_extraction_s_per_1000.toFixed(2)} s per 1,000 customers and is shared by all tabular models.`, { size: 20, after: 80 }));

// ---------------- V. Proposed
push(H1("V. Proposed Method: Gap-XGB"));
push(H2("A. Motivation"));
push(P("The literature gap (Section II-F) combines an unexamined signal and an unaddressed decision problem. In SGCC, theft customers are missing more days than honest ones (median 21.4% vs 9.3%, Section III-A), yet the reviewed papers fill or drop the gaps {file26, rahaman26}. We hypothesise that the //structure// of missing readings (how many, how long, how fragmented) is informative, and that a threshold chosen to minimise explicit cost serves a utility better than a default 0.5 or an F1-optimal threshold. Gap-XGB therefore combines (i) three gap features computed on the raw series, (ii) per-customer repair for the consumption features, and (iii) a cost-optimal threshold selected on validation data."));
push(...fig("fig_block_diagram.png", 570, "Block diagram of Gap-XGB. Red: gap features from raw data; blue: consumption features after per-customer repair; yellow: cost-based threshold from validation data."));
push(H2("B. Algorithm"));
push(...code([
  "Input: raw readings R (N x T, NaN = missing), labels y, costs C_FP, C_FN",
  "1  split customers (stratified): TRAIN, VAL, TEST",
  "2  for each customer i (own row only):",
  "3      g_i  <- [frac_missing, longest_gap/T, n_gap_blocks] from R_i",
  "4      A_i  <- winsorise(interpolate(R_i), mean+3*sd)",
  "5      c_i  <- 42 consumption features from A_i",
  "6      x_i  <- concat(c_i, g_i)                      # 45 features",
  "7  fit XGBoost on TRAIN (class weight, early stopping on VAL PR-AUC)",
  "8  s_VAL <- model(x_VAL)",
  "9  tau* <- argmin_tau  C_FP*FP(tau) + C_FN*FN(tau)  on (s_VAL, y_VAL)",
  "10 deployment: inspect customer j  iff  model(x_j) >= tau*",
]));
push(H2("C. What is new"));
push(P("The closest prior work is the Optuna-tuned XGBoost of Abro //et al.// {abro26}, the high-missing-customer filtering of File {file26}, the hybrid repair pipeline of Rahaman and Idris {rahaman26} and the Isolation-Forest-plus-XGBoost model of Monteiro //et al.// {monteiro25}. Relative to them, Gap-XGB adds: **(1)** explicit gap-structure features computed before any imputation; **(2)** a validation-selected, cost-optimal threshold under stated costs with a sensitivity analysis; and **(3)** a perturbation study that tests whether the model leans on missingness. XGBoost, SHAP and interpolation are standard components; the contribution is a domain-informed feature set and decision rule, which we regard as an incremental, not a fundamental, advance."));

// ---------------- VI. Validation
push(H1("VI. Validation Protocol"));
push(tcap("HOW EACH VALIDATION REQUIREMENT IS MET"));
push(table(["Requirement", "Implementation"], [
  ["No leakage", "All feature extraction and repair are per-customer; scalers/SMOTE fitted on the training split only; thresholds and early stopping use the validation split; hyper-parameters come from a disjoint tuning partition."],
  ["Appropriate split", "Stratified customer-level split. Each customer has one label for the whole period, so deployment means scoring unseen customers; no customer is in two partitions. A temporal hold-out is not possible with one label per customer (limitation, Sec. X)."],
  ["Repeated runs", "5 seeds (0–4); mean ± SD reported."],
  ["Metrics beyond accuracy", "PR-AUC, ROC-AUC, precision, recall, F1 at the cost-optimal threshold and the F1-optimal threshold, expected cost per customer."],
  ["Cost evaluation", "C_FP = 1, C_FN = 10 (sensitivity: 5 and 20); optimal threshold on validation; cost compared with the best trivial policy (inspect nobody: 0.854)."],
  ["Statistical comparison", "Paired t-test and Wilcoxon signed-rank over seeds; exact McNemar test on seed 0."],
  ["Robustness", "Noise, extra random missing readings, extra outages, level shift; models and thresholds unchanged."],
  ["Ablation", "Removing gap features, class weighting, interpolation, and each feature group; SMOTE instead of weighting."],
  ["Interpretability / error analysis", "SHAP, median feature profiles of TP/FN/FP/TN, performance by missingness band."],
  ["Resource profile", "Training time, model size, inference latency, feature-extraction time (Table IV)."],
], [2300, 6726], { left: true, size: 17 }));

// ---------------- VII. Results
push(H1("VII. Results and Discussion"));
push(H2("A. Main results (RQ1)"));
const mainRows = T.main.rows.map(r => [r[0], r[1], r[2], r[3], r[4], r[5], r[7], r[8]]);
push(tcap("TEST PERFORMANCE, MEAN ± SD OVER 5 SPLITS (THRESHOLD = COST-OPTIMAL ON VALIDATION; C_FN/C_FP = 10)"));
push(table(["Model", "PR-AUC", "ROC-AUC", "Precision", "Recall", "F1", "Cost / customer", "Saving vs. trivial (%)"], mainRows, [1350, 1000, 1000, 1000, 1000, 1000, 1150, 1526], { size: 15, boldRow: r => r[0].startsWith("Proposed") }));
push(P("Trivial policies cost 0.854 (inspect nobody) or 0.915 (inspect everybody) per customer. Gap-XGB is best on every metric. Plain XGBoost beats the baseline, the SVM and the LSTM, and the LSTM is last. At natural prevalence the best F1 is only 0.37: the task is hard, and the 90–99% scores in Table I are not reproduced under a leakage-free customer-level protocol.", { after: 80 }));
push(...fig("fig_pr_curves.png", 330, "Precision–recall curves on the seed-0 test set."));
push(...fig("fig_confusion.png", 560, "Confusion matrices at the cost-optimal threshold (seed 0)."));
push(H2("B. Cost-based evaluation (RQ3)"));
const costRows = T.cost.rows.map(r => [r[0], r[1], r[3], r[5], r[7]]);
push(tcap("COST PER CUSTOMER UNDER DIFFERENT COST RATIOS, AND WITHOUT COST TUNING"));
push(table(["Model", "FN/FP = 5", "FN/FP = 10", "FN/FP = 20", "Default threshold, ratio 10"], costRows, [1900, 1700, 1700, 1700, 2026], { size: 17, boldRow: r => r[0].startsWith("Proposed") }));
push(P("Gap-XGB gives the lowest cost at every ratio (saving 33%, 48% and 32% against the best trivial policy at ratios 5, 10 and 20). Choosing the threshold by cost matters: for Gap-XGB the default 0.5 threshold costs 0.587, against 0.444 with the validation-selected one, a 24% reduction. Under budget limits the picture is similar:"));
const tk = T.topk;
push(tcap("INSPECTING ONLY THE HIGHEST-RISK CUSTOMERS (TEST SET, MEAN ± SD)"));
push(table(["Model", "Precision, top 5%", "Recall, top 5%", "Precision, top 10%", "Recall, top 10%"],
  [["baseline_lr", "Baseline LR"], ["xgb", "XGBoost (M1)"], ["svm_rbf", "RBF-SVM (M2)"], ["lstm", "LSTM (M3)"], ["proposed_gapxgb", "Proposed Gap-XGB"]].map(([k, n]) => [n, tk[k + "|0.05"].p, tk[k + "|0.05"].r, tk[k + "|0.1"].p, tk[k + "|0.1"].r]),
  [1900, 1800, 1700, 1900, 1726], { size: 17, boldRow: r => r[0].startsWith("Proposed") }));
push(P(`If a crew can visit only the top 5% of customers, 52.7% of Gap-XGB’s picks are thieves (6.2 times the 8.5% base rate) and 30.9% of all thieves are reached.`));
push(...fig("fig_cost_curves.png", 330, "Cost per customer versus fraction of customers inspected (seed 0 test set); dots mark the validation-selected thresholds."));
push(H2("C. Statistical comparison"));
const sigRows = T.sig.rows.filter(r => r[1] !== "f1_cost").map(r => [r[0], r[1], (+r[2]).toFixed(3), (+r[3]) < 0.001 ? "< 0.001" : (+r[3]).toFixed(4), (+r[4]).toFixed(4)]);
push(tcap("PAIRED TESTS OF GAP-XGB AGAINST EACH MODEL OVER 5 SEEDS"));
push(table(["Comparison", "Metric", "Mean difference", "Paired t-test p", "Wilcoxon p"], sigRows, [2700, 1000, 1700, 1800, 1826], { size: 17 }));
push(P("Gap-XGB is better in all five splits for every comparison, and the paired t-test gives p < 0.001 for PR-AUC and p ≤ 0.0005 for cost against all four models. The Wilcoxon p-value of 0.0625 is the smallest possible with five pairs, so it cannot fall below 0.05 whatever the effect size; we therefore base significance on the t-test and the exact McNemar test on seed 0 (p ≤ 0.0001 against every model). Splits overlap, so these p-values are slightly optimistic."));
push(H2("D. Ablation (RQ2)"));
const ablRows = T.abl.rows.map(r => [r[0], r[1], r[2], r[4], r[5], (+r[6]) ? ((+r[6]) < 0.001 ? "< 0.001" : (+r[6]).toFixed(3)) : "–"]);
push(tcap("ABLATION OF GAP-XGB (MEAN ± SD OVER 5 SPLITS)"));
push(table(["Variant", "PR-AUC", "Recall", "Cost / customer", "Δ cost", "t-test p (cost)"], ablRows, [3300, 1100, 1100, 1300, 900, 1326], { size: 16, boldRow: r => r[0].startsWith("Full") }));
push(...fig("fig_ablation.png", 380, "Ablation: test cost per customer (lower is better); error bars are one SD."));
push(P("Removing the gap features is the single most harmful change among the optional parts (cost +0.058, p = 0.0004), and gap features alone already reach PR-AUC 0.286, above the LSTM. Among consumption features the stats and trend groups matter most; removing the weekly group slightly //improves// cost (−0.011, p = 0.06), so weekly features add little. Class weighting changes nothing (p = 0.59), because cost-optimal thresholding already compensates for imbalance. SMOTE is worse than class weighting (cost +0.023, p = 0.055), and zero-fill is statistically indistinguishable from interpolation (p = 0.40)."));
push(H2("E. Robustness (RQ4)"));
const robRows = T.rob_pr.rows.map(r => {
  const lab = { noise: "noise σ", random_missing: "extra missing", outage: "3 outages (days)", level_shift: "level ×" }[r[0]] + " " + r[1];
  return [lab, ...r.slice(2).map(f3)];
});
push(tcap("TEST PR-AUC UNDER PERTURBATION (CLEAN THRESHOLDS; MEAN OF 5 SPLITS; CLEAN VALUES IN TABLE VI)"));
push(table(["Perturbation", ...T.rob_pr.cols.slice(2)], robRows, [2100, 1300, 1300, 1300, 1300, 1726], { size: 17 }));
push(...fig("fig_robustness.png", 560, "Test PR-AUC under perturbation. Thresholds from clean validation data are unchanged."));
push(P("Level shift and Gaussian noise barely affect any model (Gap-XGB loses 0.036 PR-AUC at \u03c3 = 0.3). Missing data is different. With 10% extra random gaps Gap-XGB drops from 0.418 to 0.334 PR-AUC, and at 30% to 0.315, **below plain XGBoost (0.337)**; its cost rises from 0.444 to 0.532, worse than plain XGBoost (0.502). Two 60-day outages per customer give a similar picture (0.321 versus 0.335). The behaviour of the flags shows that the gap features drive these changes, and in different directions for different kinds of gap. Ten percent random gaps create many short gap blocks and lower Gap-XGB\u2019s flag rate from 22.8% to 13.9% and its recall from 0.679 to 0.491; 60-day outages raise the flag rate to 35.6% and cut precision from 0.258 to 0.182. Plain XGBoost\u2019s flag rate stays between 21% and 31% across all tests. Because the number of gap blocks is the most influential feature (Section VII-F), shifts in it move the scores most. **This is the main failure mode of the proposed method:** it is a better model while missingness behaves as in the training data and a worse one when meters or communications degrade."));
push(H2("F. Interpretability and error analysis"));
push(...fig("fig_shap_beeswarm.png", 340, "SHAP summary for Gap-XGB (2,000 test customers, seed 0)."));
push(P("SHAP {lundberg17} attributes each prediction to features: the number of gap blocks is the most influential single feature (mean |SHAP| 0.456), followed by the SD of consumption (0.378), the maximum reading (0.230), the trend slope (0.194) and the lowest monthly level (0.186). By group, stats features carry 35% of total attribution, trend 22%, gap 20%, weekly 9%, season 7% and FFT 6%."));
const errRows = T.err.rows.map(r => [r[0], f3(r[1]), f3(r[2]), f3(r[3]), f3(r[4]), f3(r[6]), f3(r[7]), r[8]]);
push(tcap("MEDIAN FEATURE VALUES BY OUTCOME (GAP-XGB, SEED 0, COST-OPTIMAL THRESHOLD)"));
push(table(["Outcome", "Mean kWh", "CV", "Season strength", "Trend slope", "Missing fraction", "Longest gap", "n"], errRows, [1100, 1100, 900, 1300, 1100, 1300, 1226, 1000], { size: 17 }));
push(P("Caught thieves (TP) and false alarms (FP) look alike: both have high consumption variability and about 23% missing days, versus 6.5% for correctly cleared customers (TN). Missed thieves (FN) look like honest customers (missing fraction 11.6%, CV 0.455 against 0.457 for TN), which suggests that thieves with a stable, plausible profile are not separable with these features. The 1,175 false positives are mainly honest customers with many gaps and irregular load."));
const bandRows = T.band.rows.map(r => [r[0], r[1], r[2], r[3], r[4], r[5]]);
push(tcap("PERFORMANCE BY MISSING-DATA BAND (SEED 0)"));
push(table(["Missing band", "n", "Theft rate", "PR-AUC Gap-XGB", "PR-AUC XGBoost", "Recall Gap-XGB"], bandRows, [1500, 1000, 1400, 1900, 1800, 1426], { size: 17 }));
push(P("Gap features improve PR-AUC in every band, including customers with fewer than 10% missing days (0.352 vs 0.323), so the gain is not entirely a missingness shortcut. The theft rate is highest in the 30–60% band (14.6%); it is unclear whether that reflects behaviour or how the data were collected."));
push(H2("G. Discussion"));
push(P("**Why the methods differ.** XGBoost works best on the engineered features, probably because their relationships to theft are non-linear and their scales differ (we did not test this directly). The SVM may suffer from a single RBF width across 42 heterogeneous features. The LSTM has to find periodicity in 1,029 noisy inputs from 1,735 positive examples and, with a small tuning grid, was the weakest. **Comparison with the literature.** Our F1 of 0.37 contrasts with 0.9+ in many reviewed studies. A study that keeps natural prevalence reports similar difficulty ({file26}: best F1 0.259 at 7.7% prevalence). Radeef //et al.// report a higher XGBoost PR-AUC (0.653) on SGCC with CTGAN–ENN resampling {radeef26}; we have not reproduced it and cannot say whether the difference comes from features, splitting or resampling. **Meaning for the utility.** At a 10:1 cost ratio the proposed model flags about 23% of customers and halves expected cost relative to inspecting nobody, but precision is only 26%. The model is a triage tool: it is most useful as a ranking, where inspecting the top 5% finds thieves 6.2 times as often as chance. **Honest negative results.** The gap features are fragile to extra missing data, weekly features do not help, and the LSTM is not competitive here."));

// ---------------- VIII. 8-paper table
push(H1("VIII. Eight Recent Papers Using the Selected Method (XGBoost)"));
push(P("Gap-XGB builds on gradient-boosted trees (XGBoost). Table XIV summarises eight 2024–2026 studies that use XGBoost as the main detector, an ensemble component or a benchmark."));
push(tcap("RECENT XGBOOST-BASED ELECTRICITY THEFT STUDIES AND HOW THIS PROJECT ADDRESSES THEIR LIMITS"));
const eight = [
  ["abro26", "Optuna-tuned XGBoost; kNN imputation; ADASYN on training folds; SGCC; 80/20 split + 5-fold CV", "Closest tuned-XGBoost comparator that handles missing readings and imbalance in one pipeline", "Reported precision/recall imply ~99.4% accuracy against 96.6% reported, unexplained; SGCC only; held-out class counts not given", "Reports all counts and PR-AUC; compares weighting with SMOTE on one customer split; tests gap features beyond imputation"],
  ["file26", "LR, RF, RBF-SVM, weighted XGBoost with SHAP; 9 features; customers >50% missing dropped; SGCC", "Direct SGCC comparison of three of our models at natural prevalence; shows weighted SVM catches more thieves than weighted XGBoost", "Excludes 11,184 customers; aggregated features lose timing; PR-AUC unreported; SHAP direction inconsistent with text", "Keeps every customer; 45 features including trend and gaps; reports PR-AUC and cost; checks SHAP directly"],
  ["rahaman26", "Stack of NGBoost, CatBoost, LightGBM, XGBoost + XGBoost meta-learner; MICE/KNN repair; SMOTE-Tomek; NSGA-II; SGCC", "Scalable stacking with lightweight variant (about 40% lower latency)", "Single regional data set; cross-region generalisation and deployment on resource-constrained hardware not tested", "One XGBoost model with cost-optimal threshold; reports PR-AUC, recall and latency (4.7 ms per 1,000 customers)"],
  ["mehdary24", "Genetic-algorithm tuning of 11 XGBoost parameters incl. scale_pos_weight; SGCC", "Tuned vs default XGBoost: accuracy 0.82 → 0.978", "Single data set; GA variance across runs not measured; no PR-AUC, deployment or explainability", "Five-seed mean ± SD, PR-AUC and F1, SHAP, resource profile"],
  ["prusty24", "XGBoost optimised by PSO and Jaya; LoRAS oversampling; SGCC", "Second XGBoost tuning study with a different minority sampler", "Inconsistent data-set size and confusion matrix; no repeated runs; split procedure unclear", "Defined customer-level splits, repeated runs and train-only resampling (SMOTE ablation)"],
  ["huang24", "Dual-time (daily + weekly) neural fusion; XGBoost among the benchmarks; SGCC", "Daily and weekly neural branches fused; benchmarked against SVM, RF, XGBoost and neural networks; 60/70/80% training sizes", "Test class counts and sampling order not reported; no extra-missing-data stress test", "Includes an LSTM and tests extra-missing and outage perturbations"],
  ["akbar26", "Chebyshev feature-expansion network; XGBoost among the baselines; SGCC + OEDI; 5-fold CV × 5 seeds", "Chebyshev feature expansion before dense layers; compared with RF, XGBoost, CNN, LSTM, DNN, ConvLSTM; 5-fold CV over 5 seeds", "OEDI labels simulated; reported parameter count inconsistent with layer sizes; metrics differ across tables", "Real SGCC labels only; reports actual model sizes and a cost curve over thresholds"],
  ["alfaverh26", "LR, DT, RF, XGBoost, LightGBM, CatBoost, Extra Trees; SMOTE; LASSO/ReliefF; electricity + gas; OEDI", "Benchmarks seven classifiers incl. XGBoost, LightGBM and CatBoost; electricity-only vs electricity + gas; balanced vs imbalanced", "Synthetic theft labels; residential profiles harder; transfer to real theft unproven", "Uses real inspected SGCC labels; compares weighting with train-only SMOTE"],
];
push(table(["Ref.", "Method details", "Contribution", "Limitations", "How this project addresses it"], eight.map(r => [cite(r[0]), r[1], r[2], r[3], r[4]]), [480, 2150, 1900, 2250, 2246], { size: 15 }));

// ---------------- IX. Deployment & ethics
push(H1("IX. Deployment Feasibility, Ethics and Standards"));
push(P("**Feasibility.** Gap-XGB is 350 KB, trains in 2.6 s and scores 1,000 customers in 4.7 ms plus 0.49 s of feature extraction on two CPU cores, so scoring a million customers takes roughly eight minutes with no GPU; a monthly re-score is trivial. The SVM would need about 17 minutes for the same job and a 2.3 MB model, and the LSTM is smaller but less accurate. **Standards.** Meter data would arrive through DLMS/COSEM (IEC 62056) head-end systems; data handling should follow an information-security management standard such as ISO/IEC 27001 and the utility’s regulator’s rules on billing disputes and consumer data. **Ethics and societal impact.** A flag is a reason to inspect, not evidence of theft: with precision about 26%, three in four flagged customers are honest, so every flag needs human verification and a fair appeal route. Gap features could make customers with poor communication coverage (often particular neighbourhoods) over-inspected, so inspections should be audited by area. Daily consumption reveals occupancy, so identifiers should be pseudonymised and access restricted. Because performance degrades under extra missing data, the model should be monitored and retrained when meter communication changes, and the “not-thief” class may contain undetected thieves, which biases evaluation. **Safety.** Inspection crews meet hostile situations; a ranked list should help schedule visits in pairs and not push crews into high-conflict areas."));

// ---------------- X. Conclusion
push(H1("X. Conclusion, Limitations and Future Work"));
push(P("**Findings against the research questions.** (RQ1) Under a leakage-free, natural-prevalence protocol XGBoost is the best of the four standard models (PR-AUC 0.355), ahead of the RBF-SVM (0.285), the baseline (0.275) and the LSTM (0.231). (RQ2) Gap features raise PR-AUC to 0.418 and cut cost by 0.058 per customer (p < 0.001). (RQ3) Cost-optimal thresholding lowers Gap-XGB’s cost from 0.587 to 0.444, a saving of 48% relative to inspecting nobody. (RQ4) The model is robust to noise and level shift but loses its advantage over plain XGBoost when extra readings go missing."));
push(P("**Limitations.** (1) One data set (SGCC) and one label per customer, so no temporal hold-out and no cross-utility check. (2) Costs are assumptions. (3) The missingness mechanism is unknown, so the gap-feature gain may reflect how the data were collected. (4) Five seeds cannot yield a Wilcoxon p-value below 0.0625, and the splits overlap. (5) The LSTM was tuned on a small grid; CNNs and Transformers were not tested. (6) Hyper-parameters were tuned once on a tuning partition, not per seed."));
push(P("**Future work.** Validate on a second real data set with inspection labels; train with simulated outages so gap features stop being a liability; add a temporal hold-out when labels carry dates; use positive-unlabelled learning for hidden thieves; and add uncertainty estimates so that low-confidence flags can be sent for review instead of inspected."));

// ---------------- Contribution
push(H1("Contribution Statement"));
push(P("Contributions should sum to 100% and be agreed and signed by all members. Entries below are to be completed by the group; only the literature-review allocation recorded in the group’s paper tracker is pre-filled.", { size: 20 }));
push(tcap("INDIVIDUAL CONTRIBUTIONS"));
push(table(["Member", "Roll no.", "Specific tasks completed", "Contribution (%)", "Signature"], [
  ["Aima", "", "Reviewed papers P01–P03, P19, P20, P22, P23 of the tracker; [other tasks to be completed]", "", ""],
  ["Fatima", "", "Reviewed papers P04, P05, P16–P19 of the tracker; [other tasks to be completed]", "", ""],
  ["Hafsa", "", "Reviewed papers P01–P03, P12, P14, P21 of the tracker; [other tasks to be completed]", "", ""],
  ["Midhat", "", "Reviewed papers P09–P11, P15, P16 of the tracker; [other tasks to be completed]", "", ""],
], [1100, 1000, 4100, 1500, 1326], { left: true, size: 17 }));

// ---------------- References (numbered in order of first citation)
push(new Paragraph({ children: [new PageBreak()] }));
push(H1("References"));
// dataset/method refs may not yet be cited if not appearing; make sure all in REFS are cited at least once
const refParas = [];
function finish() {
  Object.keys(REFS).forEach(k => { if (!order.includes(k)) console.warn("UNCITED:", k); });
  order.forEach((k, i) => {
    const html = REFS[k];
    const parts = html.split(/(<i>[^<]+<\/i>)/g).filter(Boolean).map(p => p.startsWith("<i>") ? new TextRun({ text: p.slice(3, -4), italics: true, font: FONT, size: 19 }) : new TextRun({ text: p, font: FONT, size: 19 }));
    refParas.push(new Paragraph({ children: [new TextRun({ text: `[${i + 1}]\t`, font: FONT, size: 19 }), ...parts], tabStops: [{ type: TabStopType.LEFT, position: 540 }], indent: { left: 540, hanging: 540 }, spacing: { after: 50 }, alignment: AlignmentType.LEFT }));
  });
}
finish();

const doc = new Document({
  creator: "Group 2", title: "Gap-Aware, Cost-Optimised Gradient Boosting for Electricity Theft Detection",
  styles: { default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 22, bold: true }, paragraph: { spacing: { before: 240, after: 100 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 22, bold: true, italics: true }, paragraph: { spacing: { before: 140, after: 60 }, keepNext: true, outlineLevel: 1 } }] },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: D.LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18 })] })] }) },
    children: [...body, ...refParas]
  }]
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(__dirname, "report.docx"), buf); console.log("written", order.length, "refs"); });
