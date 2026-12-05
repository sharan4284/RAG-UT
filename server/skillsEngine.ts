import path from 'node:path';
import ExcelJS from 'exceljs';
import type {
  ExcelSkillCategory,
  ExcelSkillColumnConvention,
  ExcelSkillRuleRecord,
  PersistentStore,
} from './store.ts';

function normalizeKey(header: string): string {
  return String(header || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function inferSkillCategoryFromHeaders(
  headers: string[],
  filename: string,
  requestedCategory?: ExcelSkillCategory
): { category: ExcelSkillCategory; domain: string; worksheetPrefix: string } {
  if (requestedCategory) {
    if (requestedCategory === 'railway_excel') {
      return { category: 'railway_excel', domain: 'railway_signalling', worksheetPrefix: 'Railway_Signals' };
    }
    if (requestedCategory === 'cost_excel') {
      return { category: 'cost_excel', domain: 'cost_sheet', worksheetPrefix: 'Cost_Estimation' };
    }
    return { category: 'professional_excel', domain: 'general_technical', worksheetPrefix: 'Technical_Document' };
  }
  const hay = `${filename} ${headers.join(' ')}`.toLowerCase();
  if (/\b(signal|aspect|indication|interlocking|mast|track circuit|direction)\b/.test(hay)) {
    return { category: 'railway_excel', domain: 'railway_signalling', worksheetPrefix: 'Railway_Signals' };
  }
  if (/\b(qty|quantity|unit rate|rate|amount|tax|subtotal|grand total|boq|estimate|cost|price)\b/.test(hay)) {
    return { category: 'cost_excel', domain: 'cost_sheet', worksheetPrefix: 'Cost_Estimation' };
  }
  return { category: 'professional_excel', domain: 'general_technical', worksheetPrefix: 'Technical_Document' };
}

function classifyColumnSample(
  header: string,
  samples: Array<{ value: ExcelJS.CellValue; numFmt: string }>
): Pick<ExcelSkillColumnConvention, 'data_type' | 'num_fmt' | 'formula_hint'> {
  const hLow = header.toLowerCase();
  if (/\b(id|code|serial|sl\.?\s*no|s\.?\s*no|item no|signal id|technical code|part no|sku|ref)\b/.test(hLow)) {
    // Check if any sample has leading zero strings like "0042"
    const hasLeadingZero = samples.some((s) => typeof s.value === 'string' && /^0\d+/.test(s.value.trim()));
    if (hasLeadingZero || !/\b(serial|sl\.?\s*no|s\.?\s*no|item no)\b/.test(hLow)) {
      return { data_type: 'code_text', num_fmt: '@' };
    }
  }
  if (/\b(date|timestamp|due date|issued)\b/.test(hLow)) {
    return { data_type: 'date', num_fmt: 'yyyy-mm-dd' };
  }
  if (/\b(tax %|tax percent|gst|vat|discount %|confidence|percent)\b/.test(hLow)) {
    return { data_type: 'percentage', num_fmt: '0.00%' };
  }
  if (/\b(rate|unit rate|unit price|amount|subtotal|tax amount|grand total|total|cost|price)\b/.test(hLow)) {
    const fmt = samples.find((s) => s.numFmt && s.numFmt !== 'General')?.numFmt || '#,##0.00';
    const formulaSample = samples.find(
      (s) => s.value && typeof s.value === 'object' && 'formula' in (s.value as any)
    );
    return {
      data_type: 'currency',
      num_fmt: fmt,
      formula_hint: formulaSample ? String((formulaSample.value as any).formula || '') : undefined,
    };
  }
  if (/\b(qty|quantity|count|aspects)\b/.test(hLow)) {
    return { data_type: 'number', num_fmt: '#,##0.###' };
  }

  for (const s of samples) {
    if (s.value && typeof s.value === 'object' && 'formula' in (s.value as any)) {
      return {
        data_type: 'number',
        num_fmt: s.numFmt && s.numFmt !== 'General' ? s.numFmt : '#,##0.00',
        formula_hint: String((s.value as any).formula || ''),
      };
    }
    if (s.value instanceof Date) {
      return { data_type: 'date', num_fmt: s.numFmt || 'yyyy-mm-dd' };
    }
    if (typeof s.value === 'number') {
      if (s.numFmt && /[$€£₹]/.test(s.numFmt)) {
        return { data_type: 'currency', num_fmt: s.numFmt };
      }
      if (s.numFmt && s.numFmt.includes('%')) {
        return { data_type: 'percentage', num_fmt: s.numFmt };
      }
      return { data_type: 'number', num_fmt: s.numFmt && s.numFmt !== 'General' ? s.numFmt : '#,##0.##' };
    }
  }
  return { data_type: 'text', num_fmt: '@' };
}

/**
 * Analyzes an existing professional Excel workbook (.xlsx / .xlsm) to learn structure,
 * column conventions, number formats, formulas, header styling, and naming rules.
 * Strictly NEVER copies old business cell values into future uploads.
 */
export async function analyzeReferenceWorkbook(params: {
  store: PersistentStore;
  sessionId: string;
  filePath: string;
  workbookName: string;
  sourceDatasetId?: number | null;
  requestedCategory?: ExcelSkillCategory;
  autoApprove?: boolean;
}): Promise<ExcelSkillRuleRecord[]> {
  const { store, sessionId, filePath, workbookName, sourceDatasetId = null, requestedCategory, autoApprove = false } = params;
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);

  const createdSkills: ExcelSkillRuleRecord[] = [];
  const nowIso = new Date().toISOString();

  for (const ws of wb.worksheets) {
    if (ws.rowCount < 1) continue;
    // Detect header row (first non-empty row with >= 2 cells)
    let headerRowNum = 1;
    let headers: string[] = [];
    for (let r = 1; r <= Math.min(ws.rowCount, 10); r++) {
      const row = ws.getRow(r);
      const vals: string[] = [];
      for (let c = 1; c <= row.cellCount; c++) {
        const txt = String(row.getCell(c).text || row.getCell(c).value || '').trim();
        if (txt) vals.push(txt);
      }
      if (vals.length >= 2) {
        headerRowNum = r;
        const maxCol = row.cellCount;
        headers = [];
        for (let c = 1; c <= maxCol; c++) {
          headers.push(String(row.getCell(c).text || row.getCell(c).value || '').trim() || `Column_${c}`);
        }
        break;
      }
    }
    if (headers.length === 0) continue;

    // Sample column formats & formulas ONLY (never copy business text values into the skill)
    const columns: ExcelSkillColumnConvention[] = [];
    const formulaPatterns = new Set<string>();
    for (let c = 1; c <= headers.length; c++) {
      const samples: Array<{ value: ExcelJS.CellValue; numFmt: string }> = [];
      for (let r = headerRowNum + 1; r <= Math.min(ws.rowCount, headerRowNum + 25); r++) {
        const cell = ws.getRow(r).getCell(c);
        if (cell.value !== null && cell.value !== undefined && cell.value !== '') {
          samples.push({ value: cell.value, numFmt: String(cell.numFmt || '') });
          if (cell.value && typeof cell.value === 'object' && 'formula' in (cell.value as any)) {
            const rawFormula = String((cell.value as any).formula || '');
            // Normalize row numbers into structural formula template, e.g. SUM(G2:G10) -> SUM(col)
            const generic = rawFormula.replace(/\d+/g, '{row}');
            if (generic) formulaPatterns.add(`=${generic}`);
          }
        }
      }
      const inferred = classifyColumnSample(headers[c - 1], samples);
      columns.push({
        header: headers[c - 1],
        normalized_key: normalizeKey(headers[c - 1]),
        data_type: inferred.data_type,
        num_fmt: inferred.num_fmt,
        ...(inferred.formula_hint ? { formula_hint: inferred.formula_hint.replace(/\d+/g, '{row}') } : {}),
        required: c <= Math.min(headers.length, 4),
      });
    }

    // Read header style & view freeze/autoFilter metadata
    const hdrCell = ws.getRow(headerRowNum).getCell(1);
    const fill = (hdrCell.fill as any)?.fgColor?.argb ? `#${String((hdrCell.fill as any).fgColor.argb).slice(-6)}` : '#1E3A8A';
    const freezeRow = Number((ws.views?.[0] as any)?.ySplit || 1);
    const autoFilter = Boolean(ws.autoFilter);

    const { category, domain, worksheetPrefix } = inferSkillCategoryFromHeaders(headers, `${workbookName} ${ws.name}`, requestedCategory);
    const validationRules: string[] = [
      'Preserve leading zeros and technical abbreviations verbatim (e.g. RE, AXC, kV).',
      'Block URLs, storage addresses, and raw JSON from Excel cells.',
    ];
    if (category === 'cost_excel') {
      validationRules.push('Verify Quantity × Unit Rate = Amount and flag arithmetic mismatches.');
    }
    if (category === 'railway_excel') {
      validationRules.push('Never guess missing Signal IDs; keep unread IDs marked REVIEW_REQUIRED.');
    }

    // Versioning: if a skill with the same workbook+sheet name already exists in session, bump version
    const skillName = `${path.basename(workbookName, path.extname(workbookName))} — ${ws.name}`;
    const existing = store.state.excelSkills.find(
      (s) => s.session_id === sessionId && s.name === skillName
    );
    if (existing) {
      existing.version += 1;
      existing.columns = columns;
      existing.formula_patterns = Array.from(formulaPatterns);
      existing.formatting_rules = {
        header_fill: fill,
        freeze_row: freezeRow,
        auto_filter: autoFilter,
        border_style: 'thin',
      };
      existing.validation_rules = validationRules;
      existing.updated_at = nowIso;
      existing.version_history.push({
        version: existing.version,
        updated_at: nowIso,
        note: `Re-analyzed structure from reference workbook "${workbookName}" (${ws.name}).`,
      });
      createdSkills.push(existing);
      continue;
    }

    const rule: ExcelSkillRuleRecord = {
      id: store.nextId('excelSkill'),
      session_id: sessionId,
      name: skillName,
      category,
      domain,
      source_dataset_id: sourceDatasetId,
      source_workbook_name: workbookName,
      worksheet_prefix: ws.name.replace(/[^A-Za-z0-9_]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 24) || worksheetPrefix,
      columns,
      formula_patterns: Array.from(formulaPatterns),
      naming_convention: `${worksheetPrefix}_001`,
      formatting_rules: {
        header_fill: fill,
        freeze_row: freezeRow,
        auto_filter: autoFilter,
        border_style: 'thin',
      },
      validation_rules: validationRules,
      learned_from_corrections_count: 0,
      version: 1,
      version_history: [
        {
          version: 1,
          updated_at: nowIso,
          note: `Learned conventions from "${workbookName}" (${ws.name}); zero business data copied.`,
        },
      ],
      approval_status: autoApprove ? 'approved' : 'pending_review',
      approved_by: autoApprove ? 'system_operator' : '',
      approved_at: autoApprove ? nowIso : null,
      created_at: nowIso,
      updated_at: nowIso,
    };
    store.state.excelSkills.unshift(rule);
    createdSkills.push(rule);
  }

  store.scheduleSave();
  return createdSkills;
}

export function matchApprovedSkillsForDomain(
  store: PersistentStore,
  sessionId: string,
  domain: string
): ExcelSkillRuleRecord[] {
  const categoryMap: Record<string, ExcelSkillCategory[]> = {
    railway_signalling: ['railway_excel', 'professional_excel'],
    cost_sheet: ['cost_excel', 'professional_excel'],
    financial_invoice: ['cost_excel', 'professional_excel'],
    engineering_spec: ['professional_excel', 'railway_excel'],
  };
  const preferred = categoryMap[domain] || ['professional_excel'];
  return store.state.excelSkills
    .filter(
      (s) =>
        s.session_id === sessionId &&
        s.approval_status === 'approved' &&
        (s.domain === domain || preferred.includes(s.category))
    )
    .sort((a, b) => {
      const aExact = a.domain === domain ? 1 : 0;
      const bExact = b.domain === domain ? 1 : 0;
      if (aExact !== bExact) return bExact - aExact;
      return b.version - a.version;
    });
}

export function recordSkillCorrectionFeedback(params: {
  store: PersistentStore;
  sessionId: string;
  domain: string;
  fieldName: string;
  note: string;
}): void {
  const { store, sessionId, domain, fieldName, note } = params;
  const nowIso = new Date().toISOString();
  const matching = matchApprovedSkillsForDomain(store, sessionId, domain);
  if (matching.length > 0) {
    const skill = matching[0];
    skill.learned_from_corrections_count += 1;
    skill.version += 1;
    skill.updated_at = nowIso;
    const ruleText = `Operator verified "${fieldName}": ${note}`;
    if (!skill.validation_rules.includes(ruleText)) {
      skill.validation_rules = [...skill.validation_rules.slice(-9), ruleText];
    }
    skill.version_history.push({
      version: skill.version,
      updated_at: nowIso,
      note: ruleText,
    });
    store.scheduleSave();
  }
}
