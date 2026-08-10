import {
  AppstoreOutlined,
  AuditOutlined,
  BankOutlined,
  BellOutlined,
  BulbOutlined,
  CloseOutlined,
  CloudDownloadOutlined,
  ContactsOutlined,
  CreditCardOutlined,
  CustomerServiceOutlined,
  DollarOutlined,
  EditOutlined,
  FileDoneOutlined,
  FileSearchOutlined,
  FileTextOutlined,
  FormOutlined,
  HomeOutlined,
  HistoryOutlined,
  MenuFoldOutlined,
  MenuUnfoldOutlined,
  MessageOutlined,
  MoreOutlined,
  PlusOutlined,
  ProfileOutlined,
  ReconciliationOutlined,
  ReloadOutlined,
  SearchOutlined,
  ScheduleOutlined,
  SettingOutlined,
  ShopOutlined,
  ShoppingCartOutlined,
  ShoppingOutlined,
  SolutionOutlined,
  TagOutlined,
  UnorderedListOutlined,
  UploadOutlined,
  UserOutlined,
  WalletOutlined,
} from '@ant-design/icons';
import {
  App as AntApp,
  Avatar,
  Button,
  ConfigProvider,
  Dropdown,
  Empty,
  Form,
  Input,
  InputNumber,
  message,
  Modal,
  Pagination,
  Rate,
  Select,
  Space,
  Spin,
  Switch,
  Table,
  Tabs,
  Tag,
  Tooltip,
} from 'antd';
import type { ColumnsType } from 'antd/es/table';
import type { CSSProperties, ReactNode } from 'react';
import { useEffect, useMemo, useState } from 'react';
import { DndProvider } from 'react-dnd';
import { HTML5Backend } from 'react-dnd-html5-backend';
import { FieldControl } from './components/FieldControl';
import { DataImportModal } from './components/DataImportModal';
import type { ImportMode } from './components/DataImportModal';
import { SubtableSection } from './components/SubtableSection';
import { VersionCenter } from './components/VersionCenter';
import { VisualEditor } from './components/VisualEditor';
import defaultConfigJson from './config/system.json';
import defaultDataJson from './data/demo-data.json';
import type { DemoData, FieldConfig, ObjectConfig, PageMode, RecordData, SystemConfig, VersionSnapshot } from './types';
import { exportFieldsExcel, exportModuleDataExcel, exportModuleDataJson, exportPageDesign, exportSystemJson } from './utils/exporters';

const defaultConfig = defaultConfigJson as SystemConfig;
const defaultData = defaultDataJson as DemoData;
const STORAGE_SUFFIX = defaultConfig.meta.version.replaceAll('.', '');
const CONFIG_KEY = `df-sales-receipt-system-config-v${STORAGE_SUFFIX}`;
const DATA_KEY = `df-sales-receipt-demo-data-v${STORAGE_SUFFIX}`;
const VERSION_HISTORY_KEY = `df-crm-version-history-v${STORAGE_SUFFIX}`;

const baselineVersion: VersionSnapshot = {
  id: `baseline-${defaultConfig.meta.version}`,
  version: defaultConfig.meta.version,
  name: `v${defaultConfig.meta.version} 当前确认版`,
  description: defaultConfig.meta.description,
  createdAt: `${defaultConfig.meta.generatedAt}T09:00:00+08:00`,
  source: 'baseline',
  config: structuredClone(defaultConfig),
  data: structuredClone(defaultData),
};
const defaultVersionHistory: VersionSnapshot[] = [baselineVersion];

const iconRegistry: Record<string, ReactNode> = {
  HomeOutlined: <HomeOutlined />, BulbOutlined: <BulbOutlined />, FileTextOutlined: <FileTextOutlined />,
  ProfileOutlined: <ProfileOutlined />, SolutionOutlined: <SolutionOutlined />, FileDoneOutlined: <FileDoneOutlined />,
  FileSearchOutlined: <FileSearchOutlined />, BankOutlined: <BankOutlined />, DollarOutlined: <DollarOutlined />,
  CollectionOutlined: <WalletOutlined />, UnorderedListOutlined: <UnorderedListOutlined />,
  ContactsOutlined: <ContactsOutlined />, ShoppingOutlined: <ShoppingOutlined />, TagOutlined: <TagOutlined />,
  CustomerServiceOutlined: <CustomerServiceOutlined />, CalendarOutlined: <ScheduleOutlined />, PhoneOutlined: <CustomerServiceOutlined />,
  ShopOutlined: <ShopOutlined />, FormOutlined: <FormOutlined />, ScheduleOutlined: <ScheduleOutlined />,
  ShoppingCartOutlined: <ShoppingCartOutlined />, AuditOutlined: <AuditOutlined />, ReconciliationOutlined: <ReconciliationOutlined />,
  CreditCardOutlined: <CreditCardOutlined />, MessageOutlined: <MessageOutlined />,
};

function loadLocal<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) as T : structuredClone(fallback);
  } catch {
    return structuredClone(fallback);
  }
}

function displayValue(field: FieldConfig, value: unknown) {
  if (value === undefined || value === null || value === '') return '—';
  if (field.type === 'switch') return value ? '是' : '否';
  if (field.type === 'money') return `¥${Number(value).toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
  if (field.type === 'number') return Number(value).toLocaleString('zh-CN');
  if (field.type === 'percent') return `${Number(value).toFixed(2)}%`;
  return String(value);
}

function QueryControl({ field, value, onChange }: { field: FieldConfig; value?: unknown; onChange?: (value: unknown) => void }) {
  if (field.type === 'select') return <Select value={value as string | undefined} onChange={onChange} allowClear placeholder={`请选择${field.label}`} options={(field.options || []).map((option) => ({ value: option, label: option }))} />;
  if (['number', 'money', 'percent'].includes(field.type)) return <InputNumber value={value as number | null | undefined} onChange={onChange} controls={false} placeholder={`请输入${field.label}`} />;
  if (field.type === 'date') return <Input value={value as string | undefined} onChange={onChange} type="date" />;
  if (field.type === 'month') return <Input value={value as string | undefined} onChange={onChange} type="month" />;
  if (field.type === 'switch') return <Select value={value as boolean | undefined} onChange={onChange} allowClear placeholder={`请选择${field.label}`} options={[{ value: true, label: '是' }, { value: false, label: '否' }]} />;
  return <Input value={value as string | undefined} onChange={onChange} allowClear placeholder={`请输入${field.label}`} />;
}

function Dashboard({ config, onSelect, onOpenTodo }: { config: SystemConfig; onSelect: (key: string) => void; onOpenTodo: (objectKey: string, recordId?: string) => void }) {
  const shortcuts = config.dashboard.shortcuts.slice(0, 4);
  const recent = config.dashboard.recentObjects.slice(0, 9);
  const todos = config.dashboard.todos?.items || [];
  return (
    <div className="dashboard-page">
      <div className="workbench-title">
        <h1>{config.dashboard.title}</h1>
        <Button icon={<SettingOutlined />}>设置布局</Button>
      </div>
      <div className="workbench-top-grid">
        <section className="workbench-card quick-entry-card">
          <header><strong>快捷入口</strong><span>设置 ›</span></header>
          <div className="quick-entry-list">
            {shortcuts.map((key) => {
              const object = config.objects.find((item) => item.key === key);
              return <button key={key} onClick={() => onSelect(key)}>{iconRegistry[object?.icon || ''] || <AppstoreOutlined />}<span><b>{object?.label}</b><small>{object?.singularLabel}</small></span></button>;
            })}
          </div>
        </section>
        <section className="workbench-card profile-card">
          <div className="profile-head"><Avatar size={48}>顾</Avatar><div><span>Hello</span><strong>CRM顾问</strong></div><em>个人中心 ›</em></div>
          <dl><div><dt><UserOutlined /> 角色</dt><dd>共享运营管理</dd></div><div><dt><BankOutlined /> 组织架构</dt><dd>/东风共享运营中心</dd></div><div><dt><ProfileOutlined /> 岗位</dt><dd>CRM售前顾问</dd></div></dl>
        </section>
        <section className="workbench-card recent-card">
          <header><strong>最近访问</strong></header>
          <div className="recent-grid">
            {recent.map((key) => {
              const object = config.objects.find((item) => item.key === key);
              return <button key={key} onClick={() => onSelect(key)}>{iconRegistry[object?.icon || ''] || <AppstoreOutlined />}<span>{object?.label}</span></button>;
            })}
          </div>
        </section>
      </div>
      <div className="workbench-bottom-grid">
        <section className="workbench-card metrics-card">
          <header><div><strong>业务运营概览</strong><small>Business Operations Overview</small></div></header>
          <div className="metric-list">{config.dashboard.kpis.map((kpi, index) => <div key={kpi.key}><i className={`metric-${index + 1}`}><DollarOutlined /></i><span>{kpi.label}</span><strong>{kpi.value.toLocaleString('zh-CN')}<small>{kpi.unit}</small></strong></div>)}</div>
        </section>
        <section className="workbench-card todo-card">
          <header><div><strong>{config.dashboard.todos?.title || '待办项'}</strong><small>{config.dashboard.todos?.subtitle || '我的待处理事项'}</small></div><span>共 {todos.length} 项</span></header>
          <div className="todo-list">{todos.map((todo) => <button key={todo.key} onClick={() => onOpenTodo(todo.objectKey, todo.recordId)}>
            <i className={`todo-priority ${todo.priority === '紧急' ? 'urgent' : todo.priority === '高' ? 'high' : ''}`} />
            <span><b>{todo.title}</b><small>{todo.businessCode} · {todo.category} · {todo.owner}</small></span>
            <em>{todo.dueDate}</em><Tag color={todo.status.includes('逾期') ? 'error' : todo.status.includes('审批') ? 'processing' : 'default'}>{todo.status}</Tag>
          </button>)}</div>
        </section>
      </div>
    </div>
  );
}

interface ListPageProps {
  config: SystemConfig;
  object: ObjectConfig;
  records: RecordData[];
  onOpen: (mode: PageMode, recordId?: string) => void;
  onRestore: () => void;
  onImport: () => void;
  onCustomAction: (actionKey: string, selectedIds: React.Key[]) => void;
}

function buildTreeData(records: RecordData[], parentField: string): RecordData[] {
  const map = new Map<string, RecordData & { children?: RecordData[] }>();
  records.forEach((record) => { map.set(String(record.id), { ...record }); });
  const roots: RecordData[] = [];
  records.forEach((record) => {
    const node = map.get(String(record.id))!;
    const parentId = record[parentField];
    if (parentId && map.has(String(parentId)) && String(parentId) !== String(record.id)) {
      const parent = map.get(String(parentId))!;
      if (!parent.children) parent.children = [];
      parent.children.push(node);
    } else {
      roots.push(node);
    }
  });
  return roots;
}

function ListPage({ config, object, records, onOpen, onRestore, onImport, onCustomAction }: ListPageProps) {
  const [form] = Form.useForm();
  const [query, setQuery] = useState<Record<string, unknown>>({});
  const [quick, setQuick] = useState('');
  const [quickField, setQuickField] = useState(object.pages.list.columns[0] || object.codeField);
  const [quickExact, setQuickExact] = useState(false);
  const [expanded, setExpanded] = useState(false);
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(object.pages.list.pageSize);
  const [selected, setSelected] = useState<React.Key[]>([]);
  useEffect(() => { form.resetFields(); setQuery({}); setQuick(''); setQuickField(object.pages.list.columns[0] || object.codeField); setQuickExact(false); setPage(1); setPageSize(object.pages.list.pageSize); setExpanded(false); }, [object.codeField, object.key, object.pages.list.columns, object.pages.list.pageSize, form]);

  const fieldMap = useMemo(() => new Map(object.fields.map((field) => [field.key, field])), [object.fields]);
  const searchFields = object.pages.list.searchFields.map((key) => fieldMap.get(key)).filter((field): field is FieldConfig => Boolean(field?.visible && field.searchVisible));
  const shownSearch = expanded ? searchFields : searchFields.slice(0, object.pages.list.defaultSearchCount);
  const filtered = useMemo(() => records.filter((record) => {
    const matchQuery = Object.entries(query).every(([key, expected]) => {
      if (expected === undefined || expected === null || expected === '') return true;
      const current = record[key];
      return typeof expected === 'string' ? String(current ?? '').toLowerCase().includes(expected.toLowerCase()) : current === expected;
    });
    if (!matchQuery || !quick.trim()) return matchQuery;
    const keyword = quick.trim().toLowerCase();
    const current = String(record[quickField] ?? '').toLowerCase();
    return quickExact ? current === keyword : current.includes(keyword);
  }), [query, quick, quickExact, quickField, records]);
  const hierarchy = object.hierarchy?.enabled ? object.hierarchy : undefined;
  const treeData = useMemo(() => hierarchy ? buildTreeData(filtered, hierarchy.parentField) : filtered, [filtered, hierarchy]);
  const paged = hierarchy ? treeData : treeData.slice((page - 1) * pageSize, page * pageSize);

  const toolbarActions = object.pages.list.toolbarActions;
  const rowActions = object.pages.list.rowActions;

  const columns: ColumnsType<RecordData> = object.pages.list.columns
    .map((key) => fieldMap.get(key))
    .filter((field): field is FieldConfig => Boolean(field?.visible && field.listVisible))
    .map((field, index) => ({
      title: field.label,
      dataIndex: field.key,
      key: field.key,
      width: field.width || 130,
      ellipsis: true,
      fixed: index === 0 ? 'left' : undefined,
      align: ['number', 'money', 'percent'].includes(field.type) ? 'right' : 'left',
      render: (value, record) => {
        const content = displayValue(field, value);
        if (index === 0) return <button className="record-link" onClick={() => onOpen('detail', record.id)}>{content}</button>;
        if (field.key === object.statusField) return <Tag color={String(value).includes('完成') || String(value).includes('已') ? 'success' : 'processing'}>{content}</Tag>;
        return content;
      },
    }));
  if (rowActions.length > 0) {
    columns.push({
      title: '操作', key: 'action', width: 142, fixed: 'right',
      render: (_, record) => <Space size={2}>
        {rowActions.includes('detail') && <Button type="link" size="small" onClick={() => onOpen('detail', record.id)}>查看</Button>}
        {rowActions.includes('edit') && <Button type="link" size="small" onClick={() => onOpen('edit', record.id)}>编辑</Button>}
        {rowActions.includes('more') && <Dropdown menu={{ items: [{ key: 'copy', label: '复制新建' }, { key: 'flow', label: '查看流程关联' }] }}><Button type="link" size="small" icon={<MoreOutlined />} /></Dropdown>}
      </Space>,
    });
  }

  return (
    <div className="list-page">
      <section className="filter-panel">
        <Form form={form} onFinish={(values) => { setQuery(values); setPage(1); }}>
          <div className="filter-grid" style={{ '--query-cols': object.layout.searchColumns } as CSSProperties}>
            {shownSearch.map((field) => <Form.Item key={field.key} name={field.key} label={field.label}><QueryControl field={field} /></Form.Item>)}
          </div>
          <div className="filter-actions">
            {searchFields.length > object.pages.list.defaultSearchCount && <Button type="link" onClick={() => setExpanded(!expanded)}>{expanded ? '收起' : '更多查询条件'}</Button>}
            <Button onClick={() => { form.resetFields(); setQuery({}); setPage(1); }}>重置</Button>
            <Button type="primary" htmlType="submit" icon={<SearchOutlined />} onClick={() => { setQuery(form.getFieldsValue()); setPage(1); }}>查询</Button>
          </div>
        </Form>
      </section>
      <section className="list-panel">
        <div className="quickbar">
          <div className="quick-search">
            <Select value={quickField} options={object.pages.list.columns.map((key) => fieldMap.get(key)).filter((field): field is FieldConfig => Boolean(field)).map((field) => ({ value: field.key, label: field.label }))} onChange={setQuickField} />
            <Input allowClear value={quick} onChange={(event) => { setQuick(event.target.value); setPage(1); }} placeholder="搜索关键字" />
            <label><Switch size="small" checked={quickExact} onChange={setQuickExact} /> 精确匹配</label>
            <Button type="primary" icon={<SearchOutlined />}>查询</Button>
          </div>
          <div className="toolbar-buttons">
            {toolbarActions.includes('create') && <Button type="primary" icon={<PlusOutlined />} onClick={() => onOpen('create')}>新增</Button>}
            {toolbarActions.includes('import') && <Button icon={<UploadOutlined />} onClick={onImport}>导入</Button>}
            {toolbarActions.includes('export') && <Dropdown menu={{ items: [{ key: 'data-excel', label: '导出当前模块数据（Excel）' }, { key: 'data-json', label: '导出当前模块数据（JSON）' }, { type: 'divider' }, { key: 'fields', label: '导出字段清单' }, { key: 'design', label: '导出页面说明' }], onClick: ({ key }) => key === 'data-excel' ? exportModuleDataExcel(object, records) : key === 'data-json' ? exportModuleDataJson(object, records) : key === 'fields' ? exportFieldsExcel(config) : exportPageDesign(config) }}><Button icon={<CloudDownloadOutlined />}>导出</Button></Dropdown>}
            {toolbarActions.includes('restore') && <Tooltip title="恢复该模块演示数据"><Button icon={<ReloadOutlined />} onClick={onRestore} /></Tooltip>}
            {toolbarActions.includes('batch') && <Button icon={<SettingOutlined />} disabled={!selected.length}>批量操作</Button>}
            {(object.pages.list.customToolbarActions || []).map((action) => (
              <Button
                key={action.key}
                icon={action.icon ? iconRegistry[action.icon] || <SettingOutlined /> : undefined}
                disabled={action.requireSelection && !selected.length}
                onClick={() => onCustomAction(action.key, selected)}
              >{action.label}</Button>
            ))}
          </div>
        </div>
        <Table<RecordData>
          rowKey="id"
          size={object.layout.tableDensity === 'compact' ? 'small' : object.layout.tableDensity === 'large' ? 'large' : 'middle'}
          columns={columns}
          dataSource={paged}
          pagination={false}
          rowSelection={{ selectedRowKeys: selected, onChange: setSelected, columnWidth: 42 }}
          scroll={{ x: Math.max(1260, columns.reduce((total, column) => total + Number(column.width || 130), 0)) }}
          {...(hierarchy ? { childrenColumnName: 'children', defaultExpandAllRows: true } : {})}
        />
        {!hierarchy && <div className="pagination-row">
          <div><Select value={pageSize} options={[8, 10, 20, 50].map((value) => ({ value, label: `${value}条/页` }))} onChange={(value) => { setPageSize(value); setPage(1); }} /><span>前往</span><InputNumber min={1} max={Math.max(1, Math.ceil(filtered.length / pageSize))} value={page} controls={false} onChange={(value) => setPage(value || 1)} /><span>页</span><Pagination current={page} pageSize={pageSize} total={filtered.length} showSizeChanger={false} onChange={setPage} /></div>
          <span>当前 {(page - 1) * pageSize + (filtered.length ? 1 : 0)}-{Math.min(page * pageSize, filtered.length)}，共 {filtered.length} 条</span>
        </div>}
      </section>
    </div>
  );
}

interface RecordPageProps {
  object: ObjectConfig;
  mode: Exclude<PageMode, 'list'>;
  record?: RecordData;
  allData: DemoData;
  onBack: () => void;
  onEdit: () => void;
  onSave: (values: Record<string, unknown>) => void;
}

function RecordPage({ object, mode, record, allData, onBack, onEdit, onSave }: RecordPageProps) {
  const [form] = Form.useForm();
  const detail = mode === 'detail';
  const page = object.pages[mode];
  const initialValues = useMemo(() => {
    if (!record) return {};
    const base: Record<string, unknown> = Object.fromEntries(Object.entries(record).map(([key, value]) => [key, typeof value === 'string' && value.includes(' ') && /^\d{4}-\d{2}-\d{2}/.test(value) ? value.replace(' ', 'T') : value]));
    // 修复编辑状态下 inline 子表在 Tabs 懒加载时显示空白：提前把内联子表数组注入 form 初始值
    (object.subtables || []).forEach((subtable) => {
      if (subtable.source !== 'related' && Array.isArray(record[subtable.key])) {
        base[subtable.key] = record[subtable.key];
      }
    });
    return base;
  }, [record, object.subtables]);

  const visibleSubtables = (object.subtables || []).filter((subtable) => detail ? subtable.detailVisible : subtable.formVisible);
  const subtableLayout = page.subtableLayout || 'flat';
  const recordCode = record ? String(record[object.codeField] || '—') : '';
  const recordStatus = record ? String(record[object.statusField] || '—') : '';

  return (
    <div className="record-page">
      <header className="record-page-head">
        <div><Button type="text" className="record-back" onClick={onBack}>←</Button><strong>{record ? `${object.singularLabel}编号：${recordCode}　状态：${recordStatus}` : page.title}</strong></div>
        <Space>
          {detail ? <><Button type="primary" icon={<EditOutlined />} onClick={onEdit}>编辑</Button><Button type="primary" onClick={onBack}>返回</Button></> : <><Button onClick={onBack}>取消</Button><Button type="primary" onClick={() => form.submit()}>保存</Button></>}
        </Space>
      </header>
      <Form form={form} onFinish={onSave} className="record-form" layout="vertical">
        {page.sections.map((sectionKey) => {
          const section = object.sections.find((item) => item.key === sectionKey);
          const fields = object.fields.filter((field) => field.visible && field.section === sectionKey && (detail ? field.detailVisible : field.formVisible)).sort((a, b) => a.order - b.order);
          if (!fields.length) return null;
          const columns = detail ? object.layout.detailColumns : object.layout.formColumns;
          const summaries = detail ? visibleSubtables.flatMap((subtable) => {
            if (!subtable.summary || subtable.summary.section !== sectionKey || !record) return [];
            const rows = Array.isArray(record[subtable.key]) ? record[subtable.key] as Array<Record<string, unknown>> : [];
            const selected = rows.find((row) => row[subtable.summary!.flagField] === subtable.summary!.flagValue);
            return selected ? [{ subtable, selected }] : [];
          }) : [];
          return <section className="form-section" key={sectionKey}>
            <h3>{section?.label || sectionKey}</h3>
            {summaries.map(({ subtable, selected }) => <div className="configured-summary" key={subtable.key}>
              <strong>{subtable.summary!.title}</strong>
              <div style={{ '--summary-cols': subtable.summary!.columns || 3 } as CSSProperties}>
                {subtable.summary!.fields.map((key) => { const column = subtable.columns.find((item) => item.key === key); return <span key={key}><label>{column?.label || key}：</label>{String(selected[key] ?? '—')}</span>; })}
              </div>
            </div>)}
            <div className={`record-field-grid ${detail ? 'detail-grid' : ''}`} style={{ '--form-cols': columns } as CSSProperties}>
              {fields.map((field) => <div key={field.key} className="record-field" style={{ gridColumn: `span ${Math.min(field.span || 1, columns)}` }}>
                {detail ? <div className="detail-control"><label>{field.label}：</label><Input disabled value={displayValue(field, record?.[field.key])} /></div> : <Form.Item name={field.key} label={`${field.label}：`} initialValue={initialValues[field.key]} valuePropName={field.type === 'switch' ? 'checked' : 'value'} rules={field.required && !field.readonly ? [{ required: true, message: `请填写${field.label}` }] : undefined}><FieldControl field={field} allData={allData} /></Form.Item>}
              </div>)}
            </div>
          </section>;
        })}
        {visibleSubtables.length > 0 && (subtableLayout === 'tabs' ? (
          <section className="form-section subtable-tabs-section">
            <Tabs>
              {visibleSubtables.map((subtable) => (
                <Tabs.TabPane key={subtable.key} tab={subtable.label} forceRender>
                  <SubtableSection config={subtable} detail={detail} record={record} allData={allData} />
                </Tabs.TabPane>
              ))}
            </Tabs>
          </section>
        ) : visibleSubtables.map((subtable) => <SubtableSection key={subtable.key} config={subtable} detail={detail} record={record} allData={allData} />))}
      </Form>
    </div>
  );
}

function ConfigDrivenCrm() {
  const [config, setConfigState] = useState<SystemConfig>(() => loadLocal(CONFIG_KEY, defaultConfig));
  const [data, setDataState] = useState<DemoData>(() => loadLocal(DATA_KEY, defaultData));
  const [versions, setVersionsState] = useState<VersionSnapshot[]>(() => {
    const saved = loadLocal<VersionSnapshot[]>(VERSION_HISTORY_KEY, []);
    return saved.length ? saved : defaultVersionHistory;
  });
  const [activeKey, setActiveKey] = useState('dashboard');
  const [mode, setMode] = useState<PageMode>('list');
  const [recordId, setRecordId] = useState<string>();
  const [tabs, setTabs] = useState<string[]>(['dashboard']);
  const [editorOpen, setEditorOpen] = useState(false);
  const [versionCenterOpen, setVersionCenterOpen] = useState(false);
  const [dataImportOpen, setDataImportOpen] = useState(false);
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [menuSearch, setMenuSearch] = useState('');
  const [loading, setLoading] = useState(false);
  const [settlementGenOpen, setSettlementGenOpen] = useState(false);
  const [settlementGenSource, setSettlementGenSource] = useState<{ objectKey: string; records: RecordData[] } | null>(null);
  const [smsOpen, setSmsOpen] = useState(false);
  const [smsTargetSettlements, setSmsTargetSettlements] = useState<RecordData[]>([]);

  const object = config.objects.find((item) => item.key === activeKey);
  const records = object ? data[object.key] || [] : [];
  const record = records.find((item) => item.id === recordId);
  const rootStyle = {
    '--crm-primary': config.theme.primaryColor,
    '--crm-primary-dark': config.theme.primaryDark,
    '--crm-bg': config.theme.pageBackground,
    '--crm-header': `${config.theme.headerHeight}px`,
    '--crm-tabs': `${config.theme.tabBarHeight}px`,
    '--crm-sidebar': `${sidebarCollapsed ? 52 : config.theme.sidebarWidth}px`,
    '--crm-radius': `${config.theme.borderRadius}px`,
    '--crm-font-size': `${config.theme.fontSize}px`,
    '--crm-font-family': config.theme.fontFamily,
  } as CSSProperties;

  const setConfig = (next: SystemConfig) => {
    setConfigState(next);
    localStorage.setItem(CONFIG_KEY, JSON.stringify(next));
  };
  const setData = (next: DemoData) => {
    setDataState(next);
    localStorage.setItem(DATA_KEY, JSON.stringify(next));
  };
  const setVersions = (next: VersionSnapshot[]) => {
    setVersionsState(next);
    try {
      localStorage.setItem(VERSION_HISTORY_KEY, JSON.stringify(next));
    } catch {
      message.error('浏览器版本存储空间不足，请先导出全部版本后删除不需要的历史版本');
    }
  };

  useEffect(() => {
    if (localStorage.getItem(VERSION_HISTORY_KEY)) return;
    fetch('./version-history.json')
      .then((response) => response.ok ? response.json() as Promise<{ versions?: VersionSnapshot[] }> : Promise.reject(new Error('history')))
      .then((archive) => {
        const history = (archive.versions || []).filter((snapshot) => snapshot.version !== defaultConfig.meta.version);
        setVersions([baselineVersion, ...history]);
      })
      .catch(() => setVersions([baselineVersion]));
  }, []);

  const selectPage = (key: string) => {
    setActiveKey(key); setMode('list'); setRecordId(undefined);
    if (!tabs.includes(key)) setTabs((current) => [...current, key]);
  };
  const openTodo = (objectKey: string, todoRecordId?: string) => {
    setActiveKey(objectKey); setMode(todoRecordId ? 'detail' : 'list'); setRecordId(todoRecordId);
    if (!tabs.includes(objectKey)) setTabs((current) => [...current, objectKey]);
  };
  const openRecord = (nextMode: PageMode, nextId?: string) => { setMode(nextMode); setRecordId(nextId); };
  const closeTab = (key: string) => {
    if (key === 'dashboard') return;
    const next = tabs.filter((item) => item !== key);
    setTabs(next);
    if (activeKey === key) selectPage(next[next.length - 1] || 'dashboard');
  };

  const saveRecord = (values: Record<string, unknown>) => {
    if (!object) return;
    const now = new Date();
    const auditSubtable = (object.subtables || []).find((subtable) => subtable.behavior === 'auditLog');
    const cleanValues = Object.fromEntries(Object.entries(values).map(([key, value]) => [key, typeof value === 'string' && value.includes('T') ? value.replace('T', ' ') : value]));
    let savedId = record?.id;
    let nextRecords: RecordData[];
    if (record) {
      if (auditSubtable) {
        const existingLogs = Array.isArray(record[auditSubtable.key]) ? [...record[auditSubtable.key] as Array<Record<string, unknown>>] : [];
        const changedFields = object.fields.filter((field) => {
          const oldVal = record[field.key];
          const newVal = cleanValues[field.key];
          return String(oldVal ?? '') !== String(newVal ?? '');
        });
        const timestamp = now.toISOString().slice(0, 19).replace('T', ' ');
        changedFields.forEach((field) => {
          existingLogs.unshift({
            operation_time: timestamp,
            operator: 'CRM顾问',
            field_name: field.label,
            old_value: String(record[field.key] ?? ''),
            new_value: String(cleanValues[field.key] ?? ''),
            operation_type: '修改',
          });
        });
        if (changedFields.length) cleanValues[auditSubtable.key] = existingLogs.slice(0, 50);
      }
      nextRecords = records.map((item) => item.id === record.id ? { ...item, ...cleanValues } : item);
    } else {
      savedId = `${object.key}-${Date.now()}`;
      const sequence = records.length + 1;
      const autoValues: Record<string, unknown> = {
        [object.codeField]: `${object.codeRule.prefix}${now.getFullYear()}${String(sequence).padStart(object.codeRule.sequenceLength, '0')}`,
      };
      const statusField = object.fields.find((field) => field.key === object.statusField);
      if (statusField && !cleanValues[object.statusField]) autoValues[object.statusField] = statusField.options[0] || '新建';
      // 项目立项：组别缩写自动生成（部门缩写+年月+三位流水）
      if (object.key === 'projects' && cleanValues.project_department) {
        const abbrMap = config.meta.orgAbbreviations || {};
        const deptAbbr = abbrMap[String(cleanValues.project_department)] || String(cleanValues.project_department).slice(0, 2).toUpperCase();
        const ym = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}`;
        autoValues.group_code = `${deptAbbr}${ym}${String(sequence).padStart(3, '0')}`;
      }
      if (auditSubtable) {
        const timestamp = now.toISOString().slice(0, 19).replace('T', ' ');
        cleanValues[auditSubtable.key] = [{ operation_time: timestamp, operator: 'CRM顾问', field_name: '主表记录', old_value: '', new_value: '新增记录', operation_type: '新增' }];
      }
      nextRecords = [{ id: savedId, ...autoValues, ...cleanValues }, ...records];
    }
    setData({ ...data, [object.key]: nextRecords });
    setRecordId(savedId); setMode('detail'); message.success(record ? '保存成功' : `${object.singularLabel}已创建`);
  };

  const restoreModule = () => {
    if (!object) return;
    Modal.confirm({ title: `恢复${object.label}演示数据？`, content: '当前模块中新增和编辑的数据将被覆盖。', okText: '恢复', cancelText: '取消', onOk: () => { setData({ ...data, [object.key]: structuredClone(defaultData[object.key] || []) }); message.success('演示数据已恢复'); } });
  };
  const handleCustomAction = (actionKey: string, selectedIds: React.Key[]) => {
    if (actionKey === 'generateSettlement') {
      if (!object) return;
      const selectedRecords = records.filter((item) => selectedIds.includes(item.id));
      if (!selectedRecords.length) { message.warning('请至少选择一条记录'); return; }
      setSettlementGenSource({ objectKey: object.key, records: selectedRecords });
      setSettlementGenOpen(true);
      return;
    }
    if (actionKey === 'sendCustomerSms') {
      const selectedRecords = records.filter((item) => selectedIds.includes(item.id));
      if (!selectedRecords.length) { message.warning('请至少选择一条对账单'); return; }
      setSmsTargetSettlements(selectedRecords);
      setSmsOpen(true);
      return;
    }
  };

  const generateSettlements = (selectedRecords: RecordData[]) => {
    const settlementObject = config.objects.find((item) => item.key === 'settlements');
    if (!settlementObject) { message.error('未找到对账单对象配置'); return; }
    const existing = data.settlements || [];
    const newRecords: RecordData[] = selectedRecords.map((sourceRecord, index) => {
      const sequence = existing.length + index + 1;
      const code = `${settlementObject.codeRule.prefix}${new Date().getFullYear()}${String(sequence).padStart(settlementObject.codeRule.sequenceLength, '0')}`;
      const customerDisplay = sourceRecord.customer_unit || sourceRecord.customer_name || sourceRecord.customer_code || '客户';
      return {
        id: `settlements-gen-${Date.now()}-${index}`,
        settlement_code: code,
        settlement_name: `${customerDisplay}_${sourceRecord.business_month || ''}对账单`,
        customer_code: sourceRecord.customer_code || sourceRecord.customer_unit,
        customer_name: customerDisplay,
        settlement_cycle: '月结',
        settlement_amount_incl_tax: sourceRecord.amount_incl_tax,
        original_amount: sourceRecord.amount_incl_tax,
        settlement_status: '待确认',
        created_by: 'CRM顾问',
        creation_date: new Date().toISOString().slice(0, 19).replace('T', ' '),
        last_updated_by: 'CRM顾问',
        last_update_date: new Date().toISOString().slice(0, 19).replace('T', ' '),
      } as RecordData;
    });
    setData({ ...data, settlements: [...newRecords, ...existing] });
    message.success(`已生成 ${newRecords.length} 条对账单`);
    setSettlementGenOpen(false);
  };

  const importModuleData = (incoming: RecordData[], importMode: ImportMode) => {
    if (!object) return;
    const usedIds = new Set(records.map((item) => item.id));
    const withUniqueId = (item: RecordData, index: number) => {
      let id = item.id || `${object.key}-import-${Date.now()}-${index + 1}`;
      while (usedIds.has(id)) id = `${object.key}-import-${Date.now()}-${index + 1}-${Math.random().toString(36).slice(2, 6)}`;
      usedIds.add(id);
      return { ...item, id };
    };
    let nextRecords: RecordData[];
    if (importMode === 'replace') {
      usedIds.clear();
      nextRecords = incoming.map(withUniqueId);
    } else if (importMode === 'append') {
      nextRecords = [...incoming.map(withUniqueId), ...records];
    } else {
      const next = records.map((item) => ({ ...item }));
      const indexByCode = new Map<string, number>();
      next.forEach((item, index) => {
        const code = String(item[object.codeField] || '');
        if (code) indexByCode.set(code, index);
      });
      incoming.forEach((item, index) => {
        const code = String(item[object.codeField] || '');
        const existingIndex = code ? indexByCode.get(code) : undefined;
        if (existingIndex !== undefined) next[existingIndex] = { ...next[existingIndex], ...item, id: next[existingIndex].id };
        else next.unshift(withUniqueId(item, index));
      });
      nextRecords = next;
    }
    setData({ ...data, [object.key]: nextRecords });
    message.success(`${object.label}已导入 ${incoming.length} 条数据`);
  };

  const saveVersion = (values: { version: string; name: string; description: string }) => {
    if (versions.some((snapshot) => snapshot.version === values.version)) {
      message.error(`版本号 ${values.version} 已存在，请使用新的版本号`);
      return false;
    }
    const nextConfig: SystemConfig = { ...config, meta: { ...config.meta, version: values.version, generatedAt: new Date().toISOString().slice(0, 10) } };
    const snapshot: VersionSnapshot = {
      id: `version-${Date.now()}`,
      version: values.version,
      name: values.name.trim(),
      description: values.description?.trim() || '',
      createdAt: new Date().toISOString(),
      source: 'manual',
      config: structuredClone(nextConfig),
      data: structuredClone(data),
    };
    setConfig(nextConfig);
    setVersions([snapshot, ...versions]);
    message.success(`版本 V${values.version} 已保存`);
    return true;
  };

  const restoreVersion = (snapshot: VersionSnapshot) => {
    setConfig(structuredClone(snapshot.config));
    setData(structuredClone(snapshot.data));
    setActiveKey('dashboard'); setMode('list'); setRecordId(undefined);
    if (!tabs.includes('dashboard')) setTabs((current) => ['dashboard', ...current]);
    message.success(`已恢复到 V${snapshot.version} ${snapshot.name}`);
  };

  const deleteVersion = (snapshot: VersionSnapshot) => {
    setVersions(versions.filter((item) => item.id !== snapshot.id));
    message.success(`历史版本 V${snapshot.version} 已删除`);
  };

  const importVersions = (incoming: VersionSnapshot[]) => {
    const imported = incoming.map((snapshot, index) => ({ ...structuredClone(snapshot), id: `imported-${Date.now()}-${index + 1}`, source: 'imported' as const }));
    setVersions([...imported, ...versions]);
  };
  const resetConfig = () => {
    const next = structuredClone(defaultConfig);
    setConfig(next); setEditorOpen(false); message.success('已恢复初始系统配置');
  };
  const refresh = () => { setLoading(true); window.setTimeout(() => setLoading(false), 450); };

  const visibleObjects = config.objects.filter((item) => !menuSearch || item.label.toLowerCase().includes(menuSearch.toLowerCase()));
  return (
    <div className="crm-system" style={rootStyle}>
      <header className="top-header">
        <div className="system-brand"><span className="system-logo">DF</span><strong>{config.meta.name}</strong></div>
        <div className="tab-bar">
          {tabs.map((key) => {
            const item = key === 'dashboard' ? { label: config.navigation.home.label, icon: 'HomeOutlined' } : config.objects.find((objectItem) => objectItem.key === key);
            return <button key={key} className={activeKey === key ? 'active' : ''} onClick={() => selectPage(key)}>{iconRegistry[item?.icon || '']}{item?.label}{key !== 'dashboard' && <CloseOutlined onClick={(event) => { event.stopPropagation(); closeTab(key); }} />}</button>;
          })}
          <Dropdown menu={{ items: [{ key: 'json', label: '导出系统配置 JSON' }, { key: 'excel', label: '导出 Excel 字段清单' }, { key: 'design', label: '导出页面设计说明' }], onClick: ({ key }) => key === 'json' ? exportSystemJson(config) : key === 'excel' ? exportFieldsExcel(config) : exportPageDesign(config) }}><button className="tab-more"><PlusOutlined /></button></Dropdown>
        </div>
        <div className="header-right">
          <Tooltip title="刷新"><button onClick={refresh}><ReloadOutlined /></button></Tooltip>
          <Tooltip title="消息"><button><BellOutlined /><i>3</i></button></Tooltip>
          <span className="header-context">共享运营中心⌄</span><span className="header-context">全部数据⌄</span>
          <Avatar size={28}>顾</Avatar><span>CRM顾问⌄</span>
        </div>
      </header>
      <aside className={`left-sidebar ${sidebarCollapsed ? 'collapsed' : ''}`}>
        {!sidebarCollapsed && <div className="menu-search"><Input allowClear prefix={<SearchOutlined />} placeholder="全站搜索（⌘+/）" value={menuSearch} onChange={(event) => setMenuSearch(event.target.value)} /></div>}
        <nav>
          <button className={activeKey === 'dashboard' ? 'active' : ''} onClick={() => selectPage('dashboard')}>{iconRegistry[config.navigation.home.icon]}<span>{config.navigation.home.label}</span></button>
          {config.navigation.flat ? (
            config.navigation.flat.map((key) => {
              const item = config.objects.find((candidate) => candidate.key === key);
              if (!item || !visibleObjects.some((v) => v.key === key)) return null;
              return <button key={key} className={activeKey === key ? 'active' : ''} onClick={() => selectPage(key)}>{iconRegistry[item.icon] || <AppstoreOutlined />}<span>{item.label}</span></button>;
            })
          ) : (
            config.navigation.groups?.map((group) => <div className="menu-group" key={group.key}>
              {!sidebarCollapsed && <h4><span><AppstoreOutlined />{group.label}</span><small>›</small></h4>}
              {group.children.map((child) => {
                if (typeof child === 'string') {
                  const item = config.objects.find((candidate) => candidate.key === child);
                  if (!item || !visibleObjects.some((v) => v.key === child)) return null;
                  return <button key={child} className={activeKey === child ? 'active' : ''} onClick={() => selectPage(child)}>{iconRegistry[item.icon] || <AppstoreOutlined />}<span>{item.label}</span></button>;
                }
                // 二级菜单
                const visibleSubChildren = child.children.filter((key) => visibleObjects.some((v) => v.key === key));
                if (!visibleSubChildren.length) return null;
                return <div className="menu-subgroup" key={child.key}>
                  {!sidebarCollapsed && <h5>{child.label}</h5>}
                  {visibleSubChildren.map((key) => {
                    const item = config.objects.find((candidate) => candidate.key === key);
                    if (!item) return null;
                    return <button key={key} className={activeKey === key ? 'active' : ''} onClick={() => selectPage(key)}>{iconRegistry[item.icon] || <AppstoreOutlined />}<span>{item.label}</span></button>;
                  })}
                </div>;
              })}
            </div>)
          )}
        </nav>
        {!sidebarCollapsed && <div className="sidebar-footer">
          <Button type="text" size="small" icon={<HistoryOutlined />} onClick={() => setVersionCenterOpen(true)}>版本管理</Button>
          <Button type="text" size="small" icon={<SettingOutlined />} onClick={() => setEditorOpen(true)}>页面编辑</Button>
          <div className="sidebar-version"><SettingOutlined /> 配置版本 {config.meta.version}</div>
        </div>}
        <button className="sidebar-collapse" onClick={() => setSidebarCollapsed(!sidebarCollapsed)}>{sidebarCollapsed ? <MenuUnfoldOutlined /> : <MenuFoldOutlined />}</button>
      </aside>
      <main className="main-shell">
        <Spin spinning={loading} wrapperClassName="page-spinner">
          <div className="page-content">
            {activeKey === 'dashboard' && <Dashboard config={config} onSelect={selectPage} onOpenTodo={openTodo} />}
            {object && mode === 'list' && <ListPage key={object.key} config={config} object={object} records={records} onOpen={openRecord} onRestore={restoreModule} onImport={() => setDataImportOpen(true)} onCustomAction={handleCustomAction} />}
            {object && mode !== 'list' && <RecordPage key={`${object.key}-${mode}-${recordId || 'new'}`} object={object} mode={mode} record={record} allData={data} onBack={() => openRecord('list')} onEdit={() => openRecord('edit', recordId)} onSave={saveRecord} />}
            {!object && activeKey !== 'dashboard' && <Empty description="未找到页面配置" />}
          </div>
        </Spin>
      </main>
      <VisualEditor open={editorOpen} config={config} currentObjectKey={object?.key || config.objects[0]?.key} onClose={() => setEditorOpen(false)} onChange={setConfig} onReset={resetConfig} />
      <VersionCenter open={versionCenterOpen} currentVersion={config.meta.version} systemName={config.meta.name} versions={versions} onClose={() => setVersionCenterOpen(false)} onSave={saveVersion} onRestore={restoreVersion} onDelete={deleteVersion} onImport={importVersions} />
      {object && <DataImportModal open={dataImportOpen} object={object} onClose={() => setDataImportOpen(false)} onImport={importModuleData} />}
      <Modal
        open={settlementGenOpen}
        title="生成对账单"
        width={560}
        onCancel={() => setSettlementGenOpen(false)}
        onOk={() => settlementGenSource && generateSettlements(settlementGenSource.records)}
        okText="确认生成"
      >
        <p>已选择 <strong>{settlementGenSource?.records.length || 0}</strong> 条{settlementGenSource?.objectKey === 'businessOrders' ? '业务' : '项目'}工单，确认后将为每个客户生成一条对账单。</p>
        <Table
          size="small"
          rowKey="id"
          pagination={false}
          dataSource={settlementGenSource?.records || []}
          columns={[
            { title: '工单编号', dataIndex: 'work_order_code', ellipsis: true },
            { title: '客户运营单位', dataIndex: 'customer_unit', ellipsis: true },
            { title: '含税金额', dataIndex: 'amount_incl_tax', align: 'right', render: (v) => v ? `¥${Number(v).toLocaleString('zh-CN', { minimumFractionDigits: 2 })}` : '—' },
          ]}
        />
      </Modal>
      <Modal
        open={smsOpen}
        title="发送客户短信"
        width={640}
        onCancel={() => setSmsOpen(false)}
        onOk={() => { message.success('短信已发送（演示模式，未真实发送）'); setSmsOpen(false); }}
        okText="发送短信"
      >
        <Form layout="vertical">
          <Form.Item label="客户联系人">
            <Select placeholder="请选择客户联系人" options={(data.contacts || []).filter((c) => smsTargetSettlements.some((s) => String(s.customer_name) === String(c.customer_name))).map((c) => ({ value: c.contact_name, label: `${c.contact_name} ${c.phone || ''}` }))} />
          </Form.Item>
          <Form.Item label="短信内容">
            <Input.TextArea rows={4} defaultValue={(() => {
              const configs = (data.sms_config || []).filter((c) => c.status === '启用');
              const template = configs[0]?.sms_content || '尊敬的客户，您有 {count} 笔对账单待确认，请登录系统查看。';
              return String(template).replace('{count}', String(smsTargetSettlements.length));
            })()} />
          </Form.Item>
          <Form.Item label="服务打分">
            <Rate defaultValue={5} />
          </Form.Item>
        </Form>
      </Modal>
    </div>
  );
}

export default function App() {
  return (
    <ConfigProvider theme={{
      token: { colorPrimary: defaultConfig.theme.primaryColor, borderRadius: defaultConfig.theme.borderRadius, fontSize: defaultConfig.theme.fontSize, fontFamily: defaultConfig.theme.fontFamily, controlHeight: 30 },
      components: { Button: { borderRadius: 0 }, Input: { borderRadius: 0 }, Select: { borderRadius: 0 }, Table: { headerBg: '#fafafa', headerColor: '#4e596a', rowHoverBg: '#eaf3ff', borderColor: '#e3e6eb' } },
    }}>
      <AntApp><DndProvider backend={HTML5Backend}><ConfigDrivenCrm /></DndProvider></AntApp>
    </ConfigProvider>
  );
}
