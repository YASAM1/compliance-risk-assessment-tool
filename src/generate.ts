import ExcelJS from 'exceljs';
import path from 'path';
import fs from 'fs/promises';

// Template configuration
const TEMPLATE_SHEET_NAME = 'BLANK - Risk Assessment';
const HEADER_ROW = 6;
const FIRST_DATA_ROW = 7;
const PROJECT_ID_CELL = 'B3';
const PROJECT_NAME_CELL = 'C3';
const PROJECT_MANAGER_CELL = 'F3';

// Column mapping (1-indexed)
const COLUMNS = {
  REF_ID: 2,           // B
  TOPIC: 3,            // C
  RISK: 4,             // D
  CONTROL_ENVIRONMENT: 5, // E
  CONTROL_ACTIVITIES: 6,  // F
  PRE_SEVERITY: 7,     // G
  PRE_LIKELIHOOD: 8,   // H
  PRE_RISK_LEVEL: 9,   // I (formula)
  MITIGATIONS: 10,     // J
  INFO_COMMUNICATIONS: 11, // K
  CONTROLS_PRESENT: 12, // L
  POST_SEVERITY: 13,   // M
  POST_LIKELIHOOD: 14, // N
  POST_RISK_LEVEL: 15, // O (formula)
  ACCEPTABLE_TO_PROCEED: 16, // P
  COMMENTS_NOTES: 17,  // Q
};

// Type definitions
export interface Project {
  project_id?: string;
  project_name?: string;
  project_manager?: string;
  assessment_date?: string;
}

export interface Mitigation {
  severity?: string;
  likelihood?: string;
  risk_level?: string;
}

export interface RiskRow {
  ref_id?: string;
  topic?: string;
  risk?: string;
  control_environment?: string;
  control_activities?: string;
  pre_mitigation?: Mitigation;
  mitigations_warnings_remedies?: string;
  information_and_communications?: string;
  controls_present?: string;
  post_mitigation?: Mitigation;
  acceptable_to_proceed?: string;
  comments_and_notes?: string;
}

export interface RiskAssessmentInput {
  output?: {
    documents?: {
      project?: Project;
      risk_rows?: RiskRow[];
    };
  };
  // Also support direct structure
  documents?: {
    project?: Project;
    risk_rows?: RiskRow[];
  };
  project?: Project;
  risk_rows?: RiskRow[];
}

// Normalize input to extract project and risk_rows
function normalizeInput(input: RiskAssessmentInput | RiskAssessmentInput[]): { project: Project; risk_rows: RiskRow[] } {
  // Handle array input (like the sample)
  const data = Array.isArray(input) ? input[0] : input;

  // Try different paths to find the data
  const documents = data?.output?.documents || data?.documents || data;
  const project = documents?.project || data?.project || {};
  const risk_rows = documents?.risk_rows || data?.risk_rows || [];

  return { project, risk_rows };
}

// Map severity values from JSON to Excel format
function mapSeverity(value?: string): string {
  if (!value) return '';
  const upper = value.toUpperCase();
  const mapping: Record<string, string> = {
    'ACCEPTABLE': 'ACCEPTABLE',
    'TOLERABLE': 'TOLERABLE',
    'UNDESIRABLE': 'UNDESIRABLE',
    'INTOLERABLE': 'INTOLERABLE',
  };
  return mapping[upper] || upper;
}

// Map likelihood values from JSON to Excel format
function mapLikelihood(value?: string): string {
  if (!value) return '';
  const upper = value.toUpperCase();
  const mapping: Record<string, string> = {
    'IMPROBABLE': 'IMPROBABLE',
    'POSSIBLE': 'POSSIBLE',
    'PROBABLE': 'PROBABLE',
  };
  return mapping[upper] || upper;
}

// Map yes/no values
function mapYesNo(value?: string): string {
  if (!value) return '';
  const upper = value.toUpperCase();
  if (upper === 'YES' || upper === 'TRUE' || upper === '1') return 'YES';
  if (upper === 'NO' || upper === 'FALSE' || upper === '0') return 'NO';
  return upper;
}

// Deep clone cell style
function cloneCellStyle(sourceCell: ExcelJS.Cell): Partial<ExcelJS.Style> {
  const style: Partial<ExcelJS.Style> = {};

  if (sourceCell.font) {
    style.font = { ...sourceCell.font };
  }
  if (sourceCell.fill) {
    style.fill = JSON.parse(JSON.stringify(sourceCell.fill));
  }
  if (sourceCell.border) {
    style.border = JSON.parse(JSON.stringify(sourceCell.border));
  }
  if (sourceCell.alignment) {
    style.alignment = { ...sourceCell.alignment };
  }
  if (sourceCell.numFmt) {
    style.numFmt = sourceCell.numFmt;
  }
  if (sourceCell.protection) {
    style.protection = { ...sourceCell.protection };
  }

  return style;
}

// Copy row styles from source to target
function copyRowStyles(worksheet: ExcelJS.Worksheet, sourceRowNum: number, targetRowNum: number): void {
  const sourceRow = worksheet.getRow(sourceRowNum);
  const targetRow = worksheet.getRow(targetRowNum);

  // Copy row height
  if (sourceRow.height) {
    targetRow.height = sourceRow.height;
  }

  // Copy cell styles
  for (let col = 1; col <= COLUMNS.COMMENTS_NOTES; col++) {
    const sourceCell = sourceRow.getCell(col);
    const targetCell = targetRow.getCell(col);

    const style = cloneCellStyle(sourceCell);
    Object.assign(targetCell, { style });

    // Copy data validation if present
    if (sourceCell.dataValidation) {
      targetCell.dataValidation = { ...sourceCell.dataValidation };
    }
  }
}

// Generate the formula for risk level calculation
function getRiskLevelFormula(rowNum: number, isPostMitigation: boolean): string {
  if (isPostMitigation) {
    // Post-mitigation uses columns M (severity) and N (likelihood)
    return `IFERROR(INDEX('Matrix Key - DO NOT DELETE - '!$D$19:$G$21, MATCH($N${rowNum},'Matrix Key - DO NOT DELETE - '!$C$19:$C$21,0), MATCH($M${rowNum},'Matrix Key - DO NOT DELETE - '!$D$18:$G$18,0)),"")`;
  } else {
    // Pre-mitigation uses columns G (severity) and H (likelihood)
    return `IFERROR(INDEX('Matrix Key - DO NOT DELETE - '!$D$19:$G$21, MATCH($H${rowNum},'Matrix Key - DO NOT DELETE - '!$C$19:$C$21,0), MATCH($G${rowNum},'Matrix Key - DO NOT DELETE - '!$D$18:$G$18,0)),"")`;
  }
}

// Validate input data
export function validateInput(input: unknown): { valid: boolean; errors: string[] } {
  const errors: string[] = [];

  if (!input) {
    errors.push('Input is required');
    return { valid: false, errors };
  }

  try {
    const { project, risk_rows } = normalizeInput(input as RiskAssessmentInput | RiskAssessmentInput[]);

    if (!project && !risk_rows) {
      errors.push('Input must contain project information or risk_rows');
    }

    if (risk_rows && !Array.isArray(risk_rows)) {
      errors.push('risk_rows must be an array');
    }

    // Validate risk rows if present
    if (Array.isArray(risk_rows)) {
      risk_rows.forEach((row, index) => {
        if (row.pre_mitigation?.severity) {
          const severity = mapSeverity(row.pre_mitigation.severity);
          if (!['ACCEPTABLE', 'TOLERABLE', 'UNDESIRABLE', 'INTOLERABLE', ''].includes(severity)) {
            errors.push(`Row ${index + 1}: Invalid pre_mitigation severity value "${row.pre_mitigation.severity}"`);
          }
        }
        if (row.pre_mitigation?.likelihood) {
          const likelihood = mapLikelihood(row.pre_mitigation.likelihood);
          if (!['IMPROBABLE', 'POSSIBLE', 'PROBABLE', ''].includes(likelihood)) {
            errors.push(`Row ${index + 1}: Invalid pre_mitigation likelihood value "${row.pre_mitigation.likelihood}"`);
          }
        }
        if (row.post_mitigation?.severity) {
          const severity = mapSeverity(row.post_mitigation.severity);
          if (!['ACCEPTABLE', 'TOLERABLE', 'UNDESIRABLE', 'INTOLERABLE', ''].includes(severity)) {
            errors.push(`Row ${index + 1}: Invalid post_mitigation severity value "${row.post_mitigation.severity}"`);
          }
        }
        if (row.post_mitigation?.likelihood) {
          const likelihood = mapLikelihood(row.post_mitigation.likelihood);
          if (!['IMPROBABLE', 'POSSIBLE', 'PROBABLE', ''].includes(likelihood)) {
            errors.push(`Row ${index + 1}: Invalid post_mitigation likelihood value "${row.post_mitigation.likelihood}"`);
          }
        }
      });
    }
  } catch (err) {
    errors.push(`Failed to parse input: ${err instanceof Error ? err.message : String(err)}`);
  }

  return { valid: errors.length === 0, errors };
}

// Main generation function
export async function generateRiskAssessment(
  input: RiskAssessmentInput | RiskAssessmentInput[],
  templatePath?: string
): Promise<{ buffer: Buffer; projectId: string }> {
  // Determine template path
  const resolvedTemplatePath = templatePath || path.join(
    __dirname,
    '..',
    'IC-Simple-Compliance-Risk-Assessment-Template-Example_Google_Sheets (1).xlsx'
  );

  // Check template exists
  try {
    await fs.access(resolvedTemplatePath);
  } catch {
    throw new Error(`Template file not found at: ${resolvedTemplatePath}`);
  }

  // Load template workbook
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(resolvedTemplatePath);

  // Get the blank sheet
  const worksheet = workbook.getWorksheet(TEMPLATE_SHEET_NAME);
  if (!worksheet) {
    throw new Error(`Sheet "${TEMPLATE_SHEET_NAME}" not found in template`);
  }

  // Normalize input data
  const { project, risk_rows } = normalizeInput(input);
  const projectId = project.project_id || 'UNKNOWN';

  // Fill project metadata
  worksheet.getCell(PROJECT_ID_CELL).value = projectId;
  worksheet.getCell(PROJECT_NAME_CELL).value = project.project_name || '';
  worksheet.getCell(PROJECT_MANAGER_CELL).value = project.project_manager || '';

  // Count existing template data rows (rows with formulas in column I)
  let existingDataRows = 0;
  for (let row = FIRST_DATA_ROW; row <= worksheet.rowCount; row++) {
    const cell = worksheet.getRow(row).getCell(COLUMNS.PRE_RISK_LEVEL);
    if (cell.formula || (cell.value && typeof cell.value === 'object' && 'formula' in cell.value)) {
      existingDataRows++;
    } else {
      break;
    }
  }

  // We need to ensure we have enough rows
  const neededRows = risk_rows.length;
  const templateRowNum = FIRST_DATA_ROW; // Use first data row as template for style cloning

  // If we need more rows than exist, insert additional rows
  if (neededRows > existingDataRows) {
    const rowsToAdd = neededRows - existingDataRows;
    const insertPosition = FIRST_DATA_ROW + existingDataRows;

    // Insert rows by duplicating the template row style
    for (let i = 0; i < rowsToAdd; i++) {
      // Insert a row at the position
      worksheet.spliceRows(insertPosition + i, 0, []);

      // Copy styles from template row
      copyRowStyles(worksheet, templateRowNum, insertPosition + i);

      // Add formulas for risk level columns
      const newRowNum = insertPosition + i;
      worksheet.getRow(newRowNum).getCell(COLUMNS.PRE_RISK_LEVEL).value = {
        formula: getRiskLevelFormula(newRowNum, false),
      };
      worksheet.getRow(newRowNum).getCell(COLUMNS.POST_RISK_LEVEL).value = {
        formula: getRiskLevelFormula(newRowNum, true),
      };
    }

    // Update existing data rows after the inserted ones to fix their formulas
    for (let i = 0; i < existingDataRows; i++) {
      const actualRowNum = FIRST_DATA_ROW + neededRows - existingDataRows + i;
      // This shouldn't be necessary as spliceRows handles row references,
      // but we ensure formula consistency
    }
  }

  // Fill in the risk data
  for (let i = 0; i < risk_rows.length; i++) {
    const risk = risk_rows[i];
    const rowNum = FIRST_DATA_ROW + i;
    const row = worksheet.getRow(rowNum);

    // Write data to cells
    row.getCell(COLUMNS.REF_ID).value = risk.ref_id || '';
    row.getCell(COLUMNS.TOPIC).value = risk.topic || '';
    row.getCell(COLUMNS.RISK).value = risk.risk || '';
    row.getCell(COLUMNS.CONTROL_ENVIRONMENT).value = risk.control_environment || '';
    row.getCell(COLUMNS.CONTROL_ACTIVITIES).value = risk.control_activities || '';
    row.getCell(COLUMNS.PRE_SEVERITY).value = mapSeverity(risk.pre_mitigation?.severity);
    row.getCell(COLUMNS.PRE_LIKELIHOOD).value = mapLikelihood(risk.pre_mitigation?.likelihood);

    // Ensure formula is set for risk level (in case it was cleared)
    const preLevelCell = row.getCell(COLUMNS.PRE_RISK_LEVEL);
    if (!preLevelCell.formula && !(preLevelCell.value && typeof preLevelCell.value === 'object' && 'formula' in preLevelCell.value)) {
      preLevelCell.value = { formula: getRiskLevelFormula(rowNum, false) };
    }

    row.getCell(COLUMNS.MITIGATIONS).value = risk.mitigations_warnings_remedies || '';
    row.getCell(COLUMNS.INFO_COMMUNICATIONS).value = risk.information_and_communications || '';
    row.getCell(COLUMNS.CONTROLS_PRESENT).value = mapYesNo(risk.controls_present);
    row.getCell(COLUMNS.POST_SEVERITY).value = mapSeverity(risk.post_mitigation?.severity);
    row.getCell(COLUMNS.POST_LIKELIHOOD).value = mapLikelihood(risk.post_mitigation?.likelihood);

    // Ensure formula is set for post-mitigation risk level
    const postLevelCell = row.getCell(COLUMNS.POST_RISK_LEVEL);
    if (!postLevelCell.formula && !(postLevelCell.value && typeof postLevelCell.value === 'object' && 'formula' in postLevelCell.value)) {
      postLevelCell.value = { formula: getRiskLevelFormula(rowNum, true) };
    }

    row.getCell(COLUMNS.ACCEPTABLE_TO_PROCEED).value = mapYesNo(risk.acceptable_to_proceed);
    row.getCell(COLUMNS.COMMENTS_NOTES).value = risk.comments_and_notes || '';

    row.commit();
  }

  // Clear any extra template rows that we didn't use
  if (risk_rows.length < existingDataRows) {
    for (let i = risk_rows.length; i < existingDataRows; i++) {
      const rowNum = FIRST_DATA_ROW + i;
      const row = worksheet.getRow(rowNum);

      // Clear content but preserve formatting and formulas
      row.getCell(COLUMNS.REF_ID).value = '';
      row.getCell(COLUMNS.TOPIC).value = '';
      row.getCell(COLUMNS.RISK).value = '';
      row.getCell(COLUMNS.CONTROL_ENVIRONMENT).value = '';
      row.getCell(COLUMNS.CONTROL_ACTIVITIES).value = '';
      row.getCell(COLUMNS.PRE_SEVERITY).value = '';
      row.getCell(COLUMNS.PRE_LIKELIHOOD).value = '';
      row.getCell(COLUMNS.MITIGATIONS).value = '';
      row.getCell(COLUMNS.INFO_COMMUNICATIONS).value = '';
      row.getCell(COLUMNS.CONTROLS_PRESENT).value = '';
      row.getCell(COLUMNS.POST_SEVERITY).value = '';
      row.getCell(COLUMNS.POST_LIKELIHOOD).value = '';
      row.getCell(COLUMNS.ACCEPTABLE_TO_PROCEED).value = '';
      row.getCell(COLUMNS.COMMENTS_NOTES).value = '';

      row.commit();
    }
  }

  // Generate the buffer
  const buffer = await workbook.xlsx.writeBuffer();

  return {
    buffer: Buffer.from(buffer),
    projectId,
  };
}

export default generateRiskAssessment;
