import * as XLSX from 'xlsx';
import type { ObjectConfig, RecordData, SystemConfig, VersionSnapshot } from '../types';

const stamp = () => new Date().toISOString().slice(0, 10).replaceAll('-', '');

function downloadBlob(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
}

export function exportSystemJson(config: SystemConfig) {
  downloadBlob(
    new Blob([JSON.stringify(config, null, 2)], { type: 'application/json;charset=utf-8' }),
    `${config.meta.name}_系统配置_${stamp()}.json`,
  );
}

export function exportModuleDataJson(object: ObjectConfig, records: RecordData[]) {
  downloadBlob(
    new Blob([JSON.stringify({ objectKey: object.key, objectName: object.label, records }, null, 2)], { type: 'application/json;charset=utf-8' }),
    `${object.label}_业务数据_${stamp()}.json`,
  );
}

const safeCell = (value: unknown) => {
  const text = Array.isArray(value) ? value.join('、') : String(value ?? '');
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
};

function fieldRows(config: SystemConfig, object?: ObjectConfig) {
  const objects = object ? [object] : config.objects;
  return objects.flatMap((item) => {
    const mainRows = item.fields.slice().sort((a, b) => a.order - b.order).map((field, index) => ({
      序号: index + 1,
      对象编码: safeCell(item.key),
      对象名称: safeCell(item.label),
      字段层级: '主表字段',
      页面分区: safeCell(item.sections.find((section) => section.key === field.section)?.label || field.section),
      字段名称: safeCell(field.label),
      字段编码: safeCell(field.key),
      字段类型: safeCell(field.type),
      必填规则: safeCell(field.requiredMode),
      只读: field.readonly ? '是' : '否',
      查询显示: field.searchVisible ? '是' : '否',
      列表显示: field.listVisible ? '是' : '否',
      新增编辑显示: field.formVisible ? '是' : '否',
      详情显示: field.detailVisible ? '是' : '否',
      列表宽度: field.width,
      表单跨列: field.span,
      下拉选项: safeCell(field.options),
      字段说明: safeCell(field.description),
    }));
    const subtableRows = (item.subtables || []).flatMap((subtable) => subtable.columns.map((column, index) => ({
      序号: mainRows.length + index + 1,
      对象编码: safeCell(item.key),
      对象名称: safeCell(item.label),
      字段层级: `子表：${subtable.label}`,
      页面分区: safeCell(subtable.label),
      字段名称: safeCell(column.label),
      字段编码: safeCell(column.key),
      字段类型: safeCell(column.type),
      必填规则: column.required ? '必填' : column.readonly ? '自动' : '选填',
      只读: column.readonly ? '是' : '否',
      查询显示: '否', 列表显示: '子表', 新增编辑显示: subtable.formVisible ? '是' : '否', 详情显示: subtable.detailVisible ? '是' : '否',
      列表宽度: column.width, 表单跨列: 1, 下拉选项: safeCell(column.options), 字段说明: '',
    })));
    return [...mainRows, ...subtableRows];
  });
}

function autoWidth(sheet: XLSX.WorkSheet, rows: Array<Record<string, unknown>>) {
  const keys = Object.keys(rows[0] || {});
  sheet['!cols'] = keys.map((key) => ({
    wch: Math.min(40, Math.max(key.length * 2 + 2, ...rows.map((row) => String(row[key] ?? '').length + 2))),
  }));
  sheet['!autofilter'] = sheet['!ref'] ? { ref: sheet['!ref'] } : undefined;
}

export function exportModuleDataExcel(object: ObjectConfig, records: RecordData[]) {
  const rows = records.map((record) => {
    const row: Record<string, unknown> = { 数据ID: safeCell(record.id) };
    object.fields.slice().sort((a, b) => a.order - b.order).forEach((field) => {
      row[field.label] = safeCell(record[field.key]);
    });
    return row;
  });
  const book = XLSX.utils.book_new();
  const mainSheet = XLSX.utils.json_to_sheet(rows);
  autoWidth(mainSheet, rows);
  XLSX.utils.book_append_sheet(book, mainSheet, object.singularLabel.slice(0, 31));

  (object.subtables || []).forEach((subtable) => {
    const subtableRows = records.flatMap((record) => {
      const parentCode = String(record[object.codeField] || record.id);
      const details = Array.isArray(record[subtable.key]) ? record[subtable.key] as Array<Record<string, unknown>> : [];
      return details.map((detail) => {
        const row: Record<string, unknown> = { 主表编号: safeCell(parentCode) };
        subtable.columns.forEach((column) => { row[column.label] = safeCell(detail[column.key]); });
        return row;
      });
    });
    if (subtableRows.length) {
      const sheet = XLSX.utils.json_to_sheet(subtableRows);
      autoWidth(sheet, subtableRows);
      XLSX.utils.book_append_sheet(book, sheet, subtable.label.slice(0, 31));
    }
  });
  XLSX.writeFile(book, `${object.label}_业务数据_${stamp()}.xlsx`);
}

export function exportVersionSnapshot(snapshot: VersionSnapshot) {
  downloadBlob(
    new Blob([JSON.stringify({ packageType: 'df-crm-version', schemaVersion: 1, snapshot }, null, 2)], { type: 'application/json;charset=utf-8' }),
    `${snapshot.config.meta.name}_${snapshot.version}_${snapshot.name}_${stamp()}.json`,
  );
}

export function exportVersionArchive(systemName: string, versions: VersionSnapshot[]) {
  downloadBlob(
    new Blob([JSON.stringify({ packageType: 'df-crm-version-archive', schemaVersion: 1, exportedAt: new Date().toISOString(), versions }, null, 2)], { type: 'application/json;charset=utf-8' }),
    `${systemName}_全部历史版本_${stamp()}.json`,
  );
}

export function exportFieldsExcel(config: SystemConfig) {
  const book = XLSX.utils.book_new();
  const summary = config.objects.map((object, index) => ({
    序号: index + 1,
    对象编码: object.key,
    对象名称: object.label,
    字段数量: object.fields.length,
    子表数量: object.subtables?.length || 0,
    子表字段数: object.subtables?.reduce((sum, subtable) => sum + subtable.columns.length, 0) || 0,
    查询字段数: object.pages.list.searchFields.length,
    列表字段数: object.pages.list.columns.length,
    表单列数: object.layout.formColumns,
    详情列数: object.layout.detailColumns,
  }));
  const summarySheet = XLSX.utils.json_to_sheet(summary);
  autoWidth(summarySheet, summary);
  XLSX.utils.book_append_sheet(book, summarySheet, '对象汇总');

  const allRows = fieldRows(config);
  const allSheet = XLSX.utils.json_to_sheet(allRows);
  autoWidth(allSheet, allRows);
  XLSX.utils.book_append_sheet(book, allSheet, '完整字段清单');

  config.objects.forEach((object) => {
    const rows = fieldRows(config, object);
    const sheet = XLSX.utils.json_to_sheet(rows);
    autoWidth(sheet, rows);
    XLSX.utils.book_append_sheet(book, sheet, object.label.slice(0, 31));
  });
  XLSX.writeFile(book, `${config.meta.name}_字段清单_${stamp()}.xlsx`);
}

export function buildPageDesign(config: SystemConfig) {
  const lines: string[] = [
    `# ${config.meta.name}｜页面设计说明`, '',
    `- 配置版本：${config.meta.version}`,
    `- 参考风格：${config.theme.reference}`,
    `- 业务流程：${config.flow.map((key) => config.objects.find((item) => item.key === key)?.singularLabel || key).join(' → ')}`,
    `- 生成说明：${config.meta.regenerationHint}`, '',
    '## 全局页面结构', '',
    `- 顶部导航：高度 ${config.theme.headerHeight}px，主色 ${config.theme.primaryColor}`,
    `- 左侧菜单：宽度 ${config.theme.sidebarWidth}px` ,
    `- 页签栏：高度 ${config.theme.tabBarHeight}px`,
    '- 列表页：业务流程条 → 查询区 → 快捷搜索与按钮 → 数据列表',
    '- 新增/编辑/详情页：页面标题与操作按钮 → 业务流程条 → 分区字段表单', '',
  ];

  config.objects.forEach((object, objectIndex) => {
    const fieldMap = new Map(object.fields.map((field) => [field.key, field]));
    const describe = (keys: string[]) => keys.map((key, index) => `${index + 1}. ${fieldMap.get(key)?.label || key}（${key}）`).join('\n');
    lines.push(
      `## ${objectIndex + 1}. ${object.label}`, '',
      `- 对象编码：${object.key}`,
      `- 表单布局：${object.layout.formColumns} 列；详情布局：${object.layout.detailColumns} 列；查询布局：${object.layout.searchColumns} 列`, '',
      `### ${object.pages.list.title}｜查询区`, '', describe(object.pages.list.searchFields), '',
      `### ${object.pages.list.title}｜列表区`, '', describe(object.pages.list.columns), '',
      `### ${object.pages.create.title}`, '',
    );
    object.pages.create.sections.forEach((sectionKey) => {
      const section = object.sections.find((item) => item.key === sectionKey);
      const keys = object.fields.filter((field) => field.section === sectionKey && field.visible && field.formVisible).sort((a, b) => a.order - b.order).map((field) => field.key);
      lines.push(`#### ${section?.label || sectionKey}`, '', describe(keys), '');
    });
    (object.subtables || []).forEach((subtable) => {
      lines.push(`#### 子表：${subtable.label}`, '', ...subtable.columns.map((column, index) => `${index + 1}. ${column.label}（${column.key}，${column.type}${column.required ? '，必填' : ''}）`), '');
    });
    lines.push(`### ${object.pages.edit.title}`, '', '- 字段与新增页面一致，自动字段只读。', '', `### ${object.pages.detail.title}`, '');
    object.pages.detail.sections.forEach((sectionKey) => {
      const section = object.sections.find((item) => item.key === sectionKey);
      const keys = object.fields.filter((field) => field.section === sectionKey && field.visible && field.detailVisible).sort((a, b) => a.order - b.order).map((field) => field.key);
      lines.push(`#### ${section?.label || sectionKey}`, '', describe(keys), '');
    });
  });
  return lines.join('\n');
}

export function exportPageDesign(config: SystemConfig) {
  downloadBlob(
    new Blob([buildPageDesign(config)], { type: 'text/markdown;charset=utf-8' }),
    `${config.meta.name}_页面设计说明_${stamp()}.md`,
  );
}
