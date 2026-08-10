import { DeleteOutlined, PlusOutlined, UploadOutlined } from '@ant-design/icons';
import { Button, Empty, Form, message, Table, Upload } from 'antd';
import type { ColumnsType } from 'antd/es/table';
import type { DemoData, FieldConfig, RecordData, SubtableColumnConfig, SubtableConfig } from '../types';
import { FieldControl } from './FieldControl';
import * as XLSX from 'xlsx';
import { useEffect, useRef, useState } from 'react';

function asField(column: SubtableColumnConfig): FieldConfig {
  return {
    ...column,
    section: 'subtable', requiredMode: column.required ? '必填' : column.readonly ? '自动' : '选填',
    visible: true, searchVisible: false, listVisible: true, formVisible: true, detailVisible: true,
    span: 1, order: 0, description: '',
  };
}

function display(column: SubtableColumnConfig, value: unknown) {
  if (value === undefined || value === null || value === '') return '—';
  if (column.type === 'money') return `¥${Number(value).toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
  if (column.type === 'percent') return `${Number(value).toFixed(2)}%`;
  if (column.type === 'switch') return value ? '是' : '否';
  return String(value);
}

interface Props {
  config: SubtableConfig;
  detail: boolean;
  record?: RecordData;
  /** 全量演示数据，供 source=related 的关联子表按 relationField 拉取关联记录 */
  allData?: DemoData;
}

function normalizeSubtableRows(fileRows: Array<Record<string, unknown>>, columns: SubtableColumnConfig[]): Array<Record<string, unknown>> {
  const aliasMap = new Map<string, SubtableColumnConfig>();
  columns.forEach((column) => { aliasMap.set(column.key, column); aliasMap.set(column.label, column); });
  return fileRows.map((raw) => {
    const row: Record<string, unknown> = {};
    Object.entries(raw).forEach(([header, value]) => {
      const clean = String(header).trim();
      const column = aliasMap.get(clean);
      if (!column) return;
      if (column.type === 'number') {
        const parsed = Number(String(value).replace(/[,\s]/g, ''));
        row[column.key] = Number.isFinite(parsed) ? parsed : value;
      } else if (column.type === 'money' || column.type === 'percent') {
        const parsed = Number(String(value).replace(/[¥￥,%\s]/g, ''));
        row[column.key] = Number.isFinite(parsed) ? parsed : value;
      } else if (column.type === 'switch') {
        row[column.key] = ['是', 'true', '1', '启用', '有效'].includes(String(value).toLowerCase());
      } else {
        row[column.key] = value;
      }
    });
    return row;
  }).filter((row) => Object.keys(row).length > 0);
}

/** 根据容器宽度等比放大列宽，消除子表右侧空白 */
function scaleColumns(columns: SubtableColumnConfig[], containerWidth: number): SubtableColumnConfig[] {
  const baseTotal = columns.reduce((sum, column) => sum + (column.width || 120), 0);
  if (!baseTotal) return columns;
  const scale = Math.max(1, containerWidth / baseTotal);
  return columns.map((column) => ({
    ...column,
    width: Math.max(column.width || 120, Math.round((column.width || 120) * scale)),
  }));
}

function useSectionWidth() {
  const ref = useRef<HTMLElement>(null);
  const [width, setWidth] = useState(1200);
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    const update = () => setWidth(el.offsetWidth || 1200);
    update();
    let ro: ResizeObserver | null = null;
    if (typeof ResizeObserver !== 'undefined') {
      ro = new ResizeObserver(update);
      ro.observe(el);
    }
    window.addEventListener('resize', update);
    return () => {
      if (ro) ro.disconnect();
      window.removeEventListener('resize', update);
    };
  }, []);
  return { ref, width };
}

export function SubtableSection({ config, detail, record, allData }: Props) {
  const { ref: sectionRef, width: containerWidth } = useSectionWidth();
  const scaledColumns = scaleColumns(config.columns, containerWidth);
  const scaledTotal = scaledColumns.reduce((sum, column) => sum + column.width, 0);

  // 计算展示行：
  // - source=related：从 allData[relatedObjectKey] 中按 relationField===record[relationTargetField] 筛选关联记录，仅保留 columns 定义的字段
  // - 否则（inline）：取本记录内 record[key] 的内联行，或按 minRows 生成空行
  const relatedRows: Array<Record<string, unknown>> = (() => {
    if (config.source === 'related' && config.relatedObjectKey && config.relationField && config.relationTargetField && allData) {
      const target = record?.[config.relationTargetField];
      if (target === undefined || target === null || target === '') return [];
      const pool = allData[config.relatedObjectKey] || [];
      const colKeys = new Set(config.columns.map((c) => c.key));
      return pool
        .filter((item) => String(item[config.relationField as string]) === String(target))
        .map((item) => Object.fromEntries(Object.entries(item).filter(([k]) => colKeys.has(k))));
    }
    return [];
  })();

  const initialRows: Array<Record<string, unknown>> = config.source === 'related'
    ? relatedRows
    : Array.isArray(record?.[config.key])
      ? (record?.[config.key] as Array<Record<string, unknown>>)
      : Array.from({ length: config.minRows || 0 }, () => ({}));

  const handleFile = async (file: File, add: (defaultValue?: object) => void) => {
    try {
      let rawRows: Array<Record<string, unknown>> = [];
      if (file.name.toLowerCase().endsWith('.json')) {
        const parsed = JSON.parse(await file.text());
        rawRows = Array.isArray(parsed) ? parsed : (Array.isArray(parsed?.records) ? parsed.records : []);
      } else {
        const book = XLSX.read(await file.arrayBuffer(), { type: 'array' });
        const sheet = book.Sheets[book.SheetNames[0]];
        rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '' });
      }
      const normalized = normalizeSubtableRows(rawRows, config.columns);
      if (!normalized.length) {
        message.error('未识别到有效子表数据，请检查表头是否匹配子表字段名称或编码');
        return false;
      }
      normalized.forEach((row) => add(row));
      message.success(`已导入 ${normalized.length} 行到${config.label}`);
      return false;
    } catch {
      message.error('文件解析失败，请使用 .xlsx/.xls/.csv/.json 格式');
      return false;
    }
  };

  const emptyNode = <Empty image={Empty.PRESENTED_IMAGE_SIMPLE} description={`暂无${config.label}`} style={{ margin: '12px 0' }} />;

  // 只读视图：详情模式 或 编辑模式下的 related 子表（显示字段列，不再直接返回 null）
  if (detail || config.source === 'related') {
    const columns: ColumnsType<Record<string, unknown>> = scaledColumns.map((column) => ({
      title: column.label, dataIndex: column.key, key: column.key, width: column.width, ellipsis: true,
      align: ['number', 'money', 'percent'].includes(column.type) ? 'right' : 'left',
      render: (value) => display(column, value),
    }));
    return (
      <section className="form-section subtable-section" ref={sectionRef}>
        <h3>{config.label}<small>共 {initialRows.length} 行</small></h3>
        <Table
          rowKey={(_, index) => String(index)}
          size="small"
          columns={columns}
          dataSource={initialRows}
          pagination={false}
          scroll={{ x: scaledTotal }}
          style={{ width: '100%' }}
          locale={{ emptyText: emptyNode }}
        />
      </section>
    );
  }

  // inline 子表编辑表单
  const templateColumns = `${scaledColumns.map((column) => `${Math.max(90, column.width)}px`).join(' ')} 44px`;
  return (
    <section className="form-section subtable-section" ref={sectionRef}>
      <Form.List name={config.key} initialValue={initialRows}>
        {(rows, { add, remove }) => (
          <>
            <div className="subtable-title-row" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 12 }}>
              <h3 style={{ margin: 0 }}>{config.label}<small>支持多行信息</small></h3>
              <div className="subtable-actions" style={{ display: 'flex', gap: 12 }}>
                {config.addRowVisible !== false && <Button className="subtable-add" type="dashed" icon={<PlusOutlined />} onClick={() => add({ line_no: rows.length + 1 })}>新增行</Button>}
                {config.importVisible !== false && (
                  <Upload beforeUpload={(file) => handleFile(file as File, add)} showUploadList={false} accept=".xlsx,.xls,.csv,.json,application/json">
                    <Button icon={<UploadOutlined />}>导入</Button>
                  </Upload>
                )}
              </div>
            </div>
            <div className="subtable-scroll">
              <div className="subtable-form-grid" style={{ gridTemplateColumns: templateColumns }}>
                {scaledColumns.map((column) => <div className="subtable-header" key={column.key}>{column.required && <b>*</b>}{column.label}</div>)}
                <div className="subtable-header">操作</div>
                {rows.map((row) => <div className="subtable-form-row" style={{ gridTemplateColumns: templateColumns }} key={row.key}>
                  {scaledColumns.map((column) => <Form.Item {...row} key={column.key} name={[row.name, column.key]} rules={column.required && !column.readonly ? [{ required: true, message: `请填写${column.label}` }] : undefined}><FieldControl field={asField(column)} /></Form.Item>)}
                  <Button danger type="text" icon={<DeleteOutlined />} onClick={() => remove(row.name)} />
                </div>)}
              </div>
            </div>
          </>
        )}
      </Form.List>
    </section>
  );
}
