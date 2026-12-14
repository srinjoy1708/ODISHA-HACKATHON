import fs from 'node:fs/promises';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const runtimeModules = 'C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1213-634-0_26.1213.634.0_x64__3k8sg7r9htsxt/dependencies/node/node_modules';
const { Presentation, PresentationFile } = await import(pathToFileURL(path.join(runtimeModules, '@oai/artifact-tool/dist/artifact_tool.mjs')).href);

const root = process.cwd();
const previewDir = path.join(root, 'tmp', 'template');
const buildDir = path.join(root, 'tmp', 'smartgrid-deck-build');
const outputDir = path.join(root, 'output');
const finalPath = path.join(outputDir, 'SmartGridAI_Stage1_PitchDeck.pptx');
await fs.mkdir(buildDir, { recursive: true });
await fs.mkdir(outputDir, { recursive: true });

const W = 960;
const H = 540.018897637795;
const sx = W / 1000;
const sy = H / 563;
const navy = '#24366E';
const body = '#596373';
const orange = '#E75C31';
const pale = '#F3F6FA';
const paleBlue = '#E6F6FC';
const white = '#FFFFFF';
const font = 'Calibri';
const noLine = { style: 'solid', fill: 'none', width: 0 };

const deck = Presentation.create({ slideSize: { width: W, height: H } });

function box(slide, name, text, x, y, w, h, options = {}) {
  const shape = slide.shapes.add({
    name,
    geometry: options.geometry ?? 'textbox',
    position: { left: x * sx, top: y * sy, width: w * sx, height: h * sy },
    fill: options.fill ?? 'none',
    line: options.line ?? noLine,
    ...(options.radius ? { borderRadius: options.radius } : {}),
  });
  if (text !== undefined && text !== null) {
    shape.text = text;
    shape.text.style = {
      typeface: font,
      fontSize: options.size ?? '9.5pt',
      bold: options.bold ?? false,
      color: options.color ?? body,
      alignment: options.align ?? 'left',
      verticalAlignment: options.valign ?? 'top',
      autoFit: 'shrinkText',
      wrap: 'square',
      insets: options.insets ?? 0,
    };
  }
  return shape;
}

function mask(slide, name, x, y, w, h, fill = pale) {
  return box(slide, name, undefined, x, y, w, h, { geometry: 'rect', fill });
}

function text(slide, name, value, x, y, w, h, options = {}) {
  return box(slide, name, value, x, y, w, h, options);
}

async function addTemplateSlide(pageNo) {
  const slide = deck.slides.add();
  const imageBytes = new Uint8Array(await fs.readFile(path.join(previewDir, `hires-${pageNo}.png`)));
  slide.images.add({
    blob: imageBytes,
    contentType: 'image/png',
    alt: `Odisha Energy Innovation Hackathon 2027 template, slide ${pageNo}`,
    fit: 'cover',
    position: { left: 0, top: 0, width: W, height: H },
  });
  return slide;
}

// 1 — Cover. All fixed logos, headings, grid and footer retain the supplied template.
{
  const s = await addTemplateSlide(1);
  mask(s, 'cover-word-budget-removal', 570, 144, 383, 28, white);
  mask(s, 'cover-logo-placeholder', 766, 25, 188, 90, white);
  text(s, 'SmartGrid AI logo text', 'SMARTGRID AI', 786, 48, 155, 24, { size: '15pt', bold: true, color: navy, align: 'center', valign: 'middle' });
  text(s, 'SmartGrid AI tagline', 'INTELLIGENT GRID OPERATIONS', 778, 75, 170, 20, { size: '7.5pt', bold: true, color: orange, align: 'center', valign: 'middle' });

  mask(s, 'cover-team-name-prompt', 55, 225, 298, 30);
  text(s, 'Team name value', 'SmartGrid AI', 61, 230, 284, 23, { size: '10pt', color: navy, valign: 'middle' });
  mask(s, 'cover-category-prompt', 373, 225, 193, 30);
  text(s, 'Participant category value', 'To confirm', 380, 230, 180, 23, { size: '9.5pt', valign: 'middle' });
  mask(s, 'cover-problem-prompt', 55, 292, 510, 37);
  text(s, 'Problem statement value', 'P# to confirm — predictive distribution-grid operations', 61, 294, 494, 31, { size: '9.5pt', color: navy, valign: 'middle' });
  mask(s, 'cover-pitch-prompt', 55, 368, 510, 36);
  text(s, 'One-line pitch value', 'Uses utility data to flag transformer risk, forecast 15-minute demand and calculate feeder AT&C loss.', 61, 369, 494, 32, { size: '9pt', color: navy, valign: 'middle' });
  mask(s, 'cover-organisation-prompt', 55, 441, 245, 47);
  text(s, 'Organisation value', 'Not provided', 61, 446, 232, 35, { size: '9.5pt', valign: 'middle' });
  mask(s, 'cover-reference-prompt', 311, 441, 255, 47);
  text(s, 'Application reference value', 'Not assigned', 318, 446, 240, 35, { size: '9.5pt', valign: 'middle' });
  // Replace only the prompt row in the supplied team table; retain the grid and empty rows.
  for (const [x, w, nm] of [[600, 120, 'name'], [722, 96, 'role'], [824, 122, 'institution']]) {
    mask(s, `cover-team-${nm}-prompt`, x, 245, w, 46, pale);
    text(s, `Team ${nm} value`, 'Not provided', x + 6, 252, w - 12, 32, { size: '8.5pt', valign: 'middle' });
  }
}

// 2 — Problem. Retain four-panel layout and jury headings.
{
  const s = await addTemplateSlide(2);
  mask(s, 'problem-panel-1-copy', 67, 178, 405, 115);
  text(s, 'Problem and affected users', 'Distribution teams must act on three connected risks: transformer deterioration, demand peaks and feeder losses. Separate records can make it harder to prioritize field checks and planning.', 70, 181, 394, 101, { size: '9.5pt' });
  mask(s, 'problem-panel-2-copy', 508, 178, 420, 115);
  text(s, 'Current utility workflow', 'Working hypothesis to validate with a DISCOM: asset, demand and billing records are reviewed in separate tools or periodic reports, with manual thresholds guiding follow-up.', 511, 181, 409, 101, { size: '9.5pt' });
  mask(s, 'problem-panel-3-copy', 67, 383, 405, 116);
  text(s, 'Odisha operating context', 'A pilot must account for coastal, inland and rural feeders, uneven data quality, weather exposure and field access. The mix of conditions varies by service area.', 70, 387, 394, 100, { size: '9.5pt' });
  mask(s, 'problem-panel-4-copy', 508, 383, 420, 116, paleBlue);
  text(s, 'Baseline to beat', 'Compare with current practice on held-out feeders or time periods: persistence forecast error, alert lead time and agreement of calculated losses with audited values.', 511, 387, 409, 100, { size: '9.5pt' });
}

// 3 — Solution. Add an editable data-to-review sketch inside the template's dashed frame.
{
  const s = await addTemplateSlide(3);
  mask(s, 'solution-user-copy', 67, 177, 490, 49);
  text(s, 'Solution for operator', 'Operators upload CSV/Excel files or enter readings. Validated records update transformer health, demand forecasts, AT&C calculations, charts and alerts.', 70, 181, 480, 42, { size: '9pt' });
  mask(s, 'solution-model-copy', 67, 293, 490, 65);
  text(s, 'Explainable approach', 'The prototype uses transparent rules for asset scoring, recent demand trends adjusted by time and day, and formula-based loss calculations. It is decision support, not a trained or live utility AI model.', 70, 296, 480, 57, { size: '9pt' });
  mask(s, 'solution-flow-prompt', 63, 416, 495, 75, white);
  const nodeY = 431;
  const nodes = [
    { x: 73, w: 113, t: 'CSV / Excel\nManual entry' },
    { x: 217, w: 112, t: 'Validate &\nmap columns' },
    { x: 361, w: 115, t: '3 grid\nmodules' },
    { x: 500, w: 48, t: 'Human\nreview' },
  ];
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    box(s, `Flow node ${i + 1}`, n.t, n.x, nodeY, n.w, 43, { geometry: 'roundRect', fill: i === 3 ? paleBlue : pale, radius: 7, size: '7.5pt', bold: true, color: navy, align: 'center', valign: 'middle', insets: 3 });
  }
  for (const [x, w] of [[187, 27], [330, 28], [477, 22]]) {
    box(s, `Flow arrow ${x}`, '›', x, nodeY + 9, w, 25, { size: '19pt', bold: true, color: '#32B7D9', align: 'center', valign: 'middle' });
  }
  mask(s, 'solution-essential-data', 608, 180, 326, 47);
  text(s, 'Essential data', 'Transformer ID, zone, load, temperature, oil and age; timestamped zone demand; feeder input, billed energy and collection values.', 611, 183, 314, 41, { size: '9pt' });
  mask(s, 'solution-nice-data', 608, 264, 326, 47);
  text(s, 'Helpful additional data', 'Maintenance history, outage logs, weather, calendar and data-quality flags. Use revenue billed/collected for standard collection efficiency.', 611, 267, 314, 41, { size: '9pt' });
  mask(s, 'solution-stage2-copy', 608, 391, 326, 101, paleBlue);
  text(s, 'Stage 2 build and test', 'Test file parsing, mapping, missing values and duplicates. With DISCOM-approved data, tune scores and forecasts; hold out feeders or dates and compare with simple baselines. Reconcile AT&C against revenue records.', 611, 395, 314, 91, { size: '9pt' });
}

// 4 — Feasibility. Keep the score cards, risk table and all fixed panel titles.
{
  const s = await addTemplateSlide(4);
  mask(s, 'innovation-copy', 67, 177, 274, 110);
  text(s, 'What is new or better', 'One validated workspace connects asset risk, 15-minute demand and feeder losses. Operators can trace each output to uploaded records and review it before acting.', 70, 181, 267, 98, { size: '9.0pt' });
  mask(s, 'validation-copy', 383, 177, 552, 49);
  text(s, 'Validation approach', 'Use time- or feeder-based holdouts to avoid testing on records used for tuning. Compare forecasts, risk alerts and loss calculations with agreed baselines.', 386, 181, 540, 40, { size: '9pt' });
  for (const [x, title, value] of [[385, 'Metric', 'MAE; alert lead time'], [570, 'Baseline score', 'Set on pilot data'], [755, 'Your target', 'Beat baseline']]) {
    mask(s, `${title} value patch`, x, 235, 174, 53, white);
    text(s, `${title} label`, title, x + 9, 239, 156, 15, { size: '8pt', bold: true, color: navy, valign: 'middle' });
    text(s, `${title} value`, value, x + 9, 257, 156, 25, { size: '8pt', color: body, valign: 'middle' });
  }
  mask(s, 'team-experience-copy', 67, 383, 274, 116);
  text(s, 'Team experience', 'The team has built a React/TypeScript prototype with CSV and Excel parsing, data validation, dashboards and explainable calculations. Utility-domain experience was not supplied.', 70, 387, 267, 103, { size: '9pt' });
  // Risk table rows: leave its navy header and pale grid intact.
  mask(s, 'risk-row-one-text', 389, 405, 535, 28, white);
  text(s, 'Risk one', 'Missing or inconsistent readings', 392, 407, 245, 24, { size: '8pt', valign: 'middle' });
  text(s, 'Mitigation one', 'Required fields, ranges, duplicate checks and row-level report', 641, 407, 280, 24, { size: '8pt', valign: 'middle' });
  mask(s, 'risk-row-two-text', 389, 434, 535, 29, white);
  text(s, 'Risk two', 'False alerts or model drift', 392, 437, 245, 24, { size: '8pt', valign: 'middle' });
  text(s, 'Mitigation two', 'Held-out evaluation, visible drivers and field review; no automatic control', 641, 436, 280, 26, { size: '7.5pt', valign: 'middle' });
}

// 5 — Impact. Avoid unsupported savings and time claims; make the pilot measurement plan explicit.
{
  const s = await addTemplateSlide(5);
  for (const [x, title, value, copy] of [
    [52, 'Money impact', 'TBD', 'Estimate after pilot using verified loss reduction and DISCOM tariff/revenue inputs.'],
    [358, 'Energy impact', 'TBD', 'Measure reconciled MWh recovered or avoided against the feeder baseline.'],
    [660, 'Time impact', 'TBD', 'Measure weekly review and field-triage hours before and during the pilot.'],
  ]) {
    mask(s, `${title} value and assumption`, x + 12, 154, 274, 100, pale);
    text(s, `${title} value`, value, x + 18, 162, 245, 39, { size: '21pt', bold: true, color: navy, valign: 'middle' });
    text(s, `${title} assumption`, copy, x + 18, 203, 260, 46, { size: '8.5pt' });
  }
  const panels = [
    [50, 'Daily user', 'DISCOM asset, planning and loss teams use alerts and forecasts to prioritize checks and schedules.'],
    [277, 'Run cost', 'Hosting, utility integration, data quality support and model upkeep; quantify with the pilot partner.'],
    [508, 'Pilot to state', 'Start with one willing service area; expand only after data and performance checks pass.'],
    [736, 'Safe and explainable', 'Minimize personal data, show input drivers and keep people responsible for field decisions.'],
  ];
  for (const [x, title, copy] of panels) {
    const isLast = title === 'Safe and explainable';
    const panelWidth = title === 'Daily user' || title === 'Pilot to state' ? 213 : 216;
    mask(s, `${title} body mask`, x + 12, 320, panelWidth - 24, 178, isLast ? paleBlue : pale);
    text(s, `${title} body`, copy, x + 18, 325, panelWidth - 36, 142, { size: '8.5pt' });
  }
}

// 6 — Commercial case. All forecasts remain explicitly unpriced until partner inputs exist.
{
  const s = await addTemplateSlide(6);
  const topCards = [
    [69, 'Who pays and why', 'A DISCOM or distribution utility may fund a pilot if verified reliability, planning or loss outcomes justify the spend.'],
    [376, 'Revenue or saving model', 'Potential model: annual software licence plus onboarding, integration and support. Savings must be verified against a baseline.'],
    [681, 'MVP scope and cost', 'MVP: validated ingestion and three modules. Duration and ₹ cost require partner scope, data access and procurement inputs.'],
  ];
  for (const [x, title, copy] of topCards) {
    mask(s, `${title} prompt removal`, x, 178, 260, 72, pale);
    text(s, `${title} copy`, copy, x + 1, 181, 249, 66, { size: '8pt' });
  }
  const cols = [230, 316, 402, 488];
  const rows = [397, 428, 459];
  const rowData = [
    ['Cost', 'TBD'],
    ['Revenue or saving', 'TBD'],
    ['Net cash flow', 'TBD'],
  ];
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < cols.length; c++) {
      mask(s, `Cash flow cell ${r + 1}-${c + 1}`, cols[c], rows[r], 82, 28, white);
      text(s, `Cash flow value ${r + 1}-${c + 1}`, 'TBD', cols[c] + 4, rows[r] + 3, 72, 22, { size: '8.5pt', color: body, valign: 'middle' });
    }
    // Keep the source row label as the template has it; retained for rowData readability.
    void rowData[r];
  }
  for (const [name, y] of [['ROI', 365], ['IRR', 406], ['Payback period', 448]]) {
    mask(s, `${name} metric placeholder`, 630, y, 300, 37, white);
    text(s, `${name} label`, name, 640, y + 2, 278, 14, { size: '8pt', bold: true, color: navy, valign: 'middle' });
    text(s, `${name} value`, 'TBD', 640, y + 17, 278, 16, { size: '8pt', color: body, valign: 'middle' });
  }
}

if (deck.slides.items.length !== 6) throw new Error(`Expected six slides; got ${deck.slides.items.length}`);
for (const [index, slide] of deck.slides.items.entries()) {
  const png = await deck.export({ slide, format: 'png', scale: 1 });
  await fs.writeFile(path.join(buildDir, `slide-${index + 1}.png`), new Uint8Array(await png.arrayBuffer()));
}
const montage = await deck.export({ format: 'webp', montage: true, scale: 0.6 });
await fs.writeFile(path.join(buildDir, 'montage.webp'), new Uint8Array(await montage.arrayBuffer()));
const pptx = await PresentationFile.exportPptx(deck);
await pptx.save(path.join(buildDir, 'candidate.pptx'));

const skillDir = 'C:/Users/HP/.codex/plugins/cache/openai-primary-runtime/presentations/26.1213.11034/skills/presentations';
const { finalizePresentation } = await import(pathToFileURL(path.join(skillDir, 'container_tools/artifact_tool_utils.mjs')).href);
const finalizer = await finalizePresentation({
  workspaceDir: root,
  candidatePath: path.join(buildDir, 'candidate.pptx'),
  finalPath,
  pythonExecutable: 'C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1213-634-0_26.1213.634.0_x64__3k8sg7r9htsxt/dependencies/python/python.exe',
  integrityValidatorPath: path.join(skillDir, 'container_tools/inspect_presentation_package_integrity.py'),
  layoutValidatorPath: path.join(skillDir, 'container_tools/inspect_presentation_layout_geometry.py'),
  layoutArgs: ['--expected-slide-size-emu', '9144000,5143680', '--validate-bullet-geometry', '--cover-role', 'cover'],
  requestedSlideCount: 6,
  approvedFixedTemplateSlideCount: 6,
  requiredNativeTableOwnerSlides: [],
  fontPolicy: { basis: 'reference', families: [font], referencePath: 'C:/Users/HP/Downloads/Stage 1 Pitch Deck Template PDF.pdf', referenceSha256: 'a83e9895555b3c956ba75ed5851af459edf3132ec5c3d60fe4dcd7ee1435bb00' },
  verifyArtifactToolImport: true,
  receiptPath: path.join(buildDir, 'validation-final.json'),
});
console.log(JSON.stringify({ finalPath, finalizer, buildDir }));
