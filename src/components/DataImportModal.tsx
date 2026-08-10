import { FileExcelOutlined, InboxOutlined, UploadOutlined } from '@ant-design/icons';
import { Alert, Button, Form, message, Modal, Radio, Space, Table, Tag } from 'antd';
import type { ColumnsType } from 'antd/es/table';
import { useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import type { FieldConfig, ObjectConfig, RecordData } from '../types';

export type ImportMode = 'merge' | 'append' | 'replace';

interface Props {
  open: boolean;
  object: ObjectConfig;
  onClose: () => void;
  onImport: (records: RecordData[], mode: ImportMode) => void;
}

const normalizeNumber = (value: unknown) => {
  const parsed = Number(String(value ?? '').replace(/[¥￥,%\s]/g, ''));
  return Number.isFinite(parsed) ? parsed : value;
};

function normalizeValue(field: FieldConfig, value: unknown) {
  if (value === undefined || value === null || value === '') return '';
  if (['number', 'money', 'percent'].includes(field.type)) return normalizeNumber(value);
  if (field.type === 'switch') return ['是', 'true', '1', '启用', '有效'].includes(String(value).toLowerCase());
  return String(value);
}

function rowsFromJson(parsed: unknown, objectKey: string): Array<Record<string, unknown>> {
  if (Array.isArray(parsed)) return parsed as Array<Record<string, unknown>>;
  if (!parsed || typeof parsed !== 'object') return [];
  const payload = parsed as Record<string, unknown>;
  if (Array.isArray(payload.records)) return payload.records as Array<Record<string, unknown>>;
  if (Array.isArray(payload[objectKey])) return payload[objectKey] as Array<Record<string, unknown>>;
  return [];
}

export function DataImportModal({ open, object, onClose, onImport }: Props) {
  const fileRef = useRef<HTMLInputElement>(null);
  const [fileName, setFileName] = useState('');
  const [rows, setRows] = useState<RecordData[]>([]);
  const [recognized, setRecognized] = useState<string[]>([]);
  const [ignored, setIgnored] = useState<string[]>([]);
  const [mode, setMode] = useState<ImportMode>('merge');

  const reset = () => { setFileName(''); setRows([]); setRecognized([]); setIgnored([]); setMode('merge'); if (fileRef.current) fileRef.current.value = ''; };
  const close = () => { reset(); onClose(); };

  const parseFile = async (file?: File) => {
    if (!file) return;
    try {
      let rawRows: Array<Record<string, unknown>> = [];
      if (file.name.toLowerCase().endsWith('.json')) {
        rawRows = rowsFromJson(JSON.parse(await file.text()), object.key);
      } else {
        const book = XLSX.read(await file.arrayBuffer(), { type: 'array' });
        const sheet = book.Sheets[book.SheetNames[0]];
        rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '' });
      }
      if (!rawRows.length) throw new Error('empty');

      const aliases = new Map<string, FieldConfig>();
      object.fields.forEach((field) => { aliases.set(field.key.trim(), field); aliases.set(field.label.trim(), field); });
      const subtableKeys = new Set((object.subtables || []).map((subtable) => subtable.key));
      const headers = Object.keys(rawRows[0]);
      const recognizedHeaders = headers.filter((header) => aliases.has(header.trim()) || ['id', '数据ID'].includes(header.trim()) || subtableKeys.has(header.trim()));
      if (!recognizedHeaders.some((header) => aliases.has(header.trim()))) throw new Error('no-fields');

      const stamp = Date.now();
      const normalized = rawRows.map((raw, index) => {
        const row: Record<string, unknown> = {};
        Object.entries(raw).forEach(([header, value]) => {
          const cleanHeader = header.trim();
          if (cleanHeader === 'id' || cleanHeader === '数据ID') row.id = String(value || '');
          const field = aliases.get(cleanHeader);
          if (field) row[field.key] = normalizeValue(field, value);
          if (subtableKeys.has(cleanHeader) && Array.isArray(value)) row[cleanHeader] = value;
        });
        row.id = String(row.id || `${object.key}-import-${stamp}-${index + 1}`);
        return row as RecordData;
      });
      setFileName(file.name);
      setRows(normalized);
      setRecognized(recognizedHeaders);
      setIgnored(headers.filter((header) => !recognizedHeaders.includes(header)));
      message.success(`已读取 ${normalized.length} 条${object.singularLabel}数据`);
    } catch (error) {
      const reason = error instanceof Error && error.message === 'no-fields' ? '文件中没有匹配当前模块的字段名称或字段编码' : '文件为空或格式不正确';
      message.error(`导入文件读取失败：${reason}`);
      reset();
    }
  };

  const previewFields = useMemo(() => object.fields.filter((field) => rows.some((row) => row[field.key] !== undefined)).slice(0, 6), [object.fields, rows]);
  const columns: ColumnsType<RecordData> = previewFields.map((field) => ({ title: field.label, dataIndex: field.key, key: field.key, ellipsis: true, width: 135 }));

  return (
    <Modal
      open={open}
      title={`导入${object.label}数据`}
      width={900}
      onCancel={close}
      onOk={() => { onImport(rows, mode); close(); }}
      okText={rows.length ? `确认导入 ${rows.length} 条` : '确认导入'}
      cancelText="取消"
      okButtonProps={{ disabled: !rows.length }}
      className="data-import-modal"
      destroyOnHidden
    >
      <Alert type="info" showIcon message="支持 Excel、CSV 和 JSON" description={`首行可使用中文字段名称或字段编码。建议先从“导出 → 导出当前模块数据”下载标准模板，再修改后导入。`} />
      <input ref={fileRef} hidden type="file" accept=".xlsx,.xls,.csv,.json,application/json" onChange={(event) => parseFile(event.target.files?.[0])} />
      <div className="import-dropzone" role="button" tabIndex={0} onClick={() => fileRef.current?.click()} onKeyDown={(event) => { if (event.key === 'Enter' || event.key === ' ') fileRef.current?.click(); }}>
        {fileName ? <FileExcelOutlined /> : <InboxOutlined />}
        <strong>{fileName || '选择要导入的数据文件'}</strong>
        <span>{fileName ? '点击可重新选择文件' : '支持 .xlsx、.xls、.csv、.json'}</span>
        <Button type="primary" icon={<UploadOutlined />}>选择文件</Button>
      </div>
      {rows.length > 0 && <>
        <div className="import-summary">
          <span>识别数据 <b>{rows.length}</b> 条</span>
          <span>匹配字段 <b>{recognized.length}</b> 个</span>
          <span>忽略字段 <b>{ignored.length}</b> 个</span>
        </div>
        <Form layout="vertical" className="import-mode-form">
          <Form.Item label="导入方式">
            <Radio.Group value={mode} onChange={(event) => setMode(event.target.value as ImportMode)}>
              <Space direction="vertical">
                <Radio value="merge">新增并更新（推荐）：按“{object.fields.find((field) => field.key === object.codeField)?.label || object.codeField}”匹配，存在则更新，不存在则新增</Radio>
                <Radio value="append">全部追加：保留现有数据并新增全部导入行</Radio>
                <Radio value="replace">覆盖当前模块：清空当前模块后使用导入数据</Radio>
              </Space>
            </Radio.Group>
          </Form.Item>
        </Form>
        <div className="import-tags"><span>已匹配：</span>{recognized.slice(0, 12).map((item) => <Tag key={item} color="blue">{item}</Tag>)}</div>
        {ignored.length > 0 && <div className="import-tags ignored"><span>将忽略：</span>{ignored.slice(0, 12).map((item) => <Tag key={item}>{item}</Tag>)}</div>}
        <h4 className="import-preview-title">数据预览（前 5 条）</h4>
        <Table<RecordData> rowKey="id" size="small" columns={columns} dataSource={rows.slice(0, 5)} pagination={false} scroll={{ x: Math.max(720, columns.length * 135) }} />
      </>}
    </Modal>
  );
}
