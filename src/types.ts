export type FieldType =
  | 'text'
  | 'textarea'
  | 'number'
  | 'money'
  | 'percent'
  | 'select'
  | 'date'
  | 'month'
  | 'datetime'
  | 'switch'
  | 'orgPicker'
  | 'employeePicker'
  | 'pricePicker';

export interface FieldConfig {
  key: string;
  label: string;
  type: FieldType;
  section: string;
  requiredMode: '必填' | '选填' | '自动' | string;
  required: boolean;
  readonly: boolean;
  visible: boolean;
  searchVisible: boolean;
  listVisible: boolean;
  formVisible: boolean;
  detailVisible: boolean;
  width: number;
  span: number;
  order: number;
  options: string[];
  description?: string;
}

export interface SectionConfig {
  key: string;
  label: string;
  collapsible: boolean;
  defaultExpanded: boolean;
}

export interface SubtableColumnConfig {
  key: string;
  label: string;
  type: FieldType;
  width: number;
  required: boolean;
  readonly: boolean;
  options: string[];
}

export interface SubtableConfig {
  key: string;
  label: string;
  relatedObjectKey?: string;
  /** 子表数据来源：inline=取本记录内 record[key] 的内联行；related=按 relationField 从 relatedObjectKey 全量数据中筛选关联记录 */
  source?: 'inline' | 'related';
  /** source=related 时，关联对象上用于匹配的字段（如 customer_name） */
  relationField?: string;
  /** source=related 时，当前记录上用于匹配的字段（如 customer_name） */
  relationTargetField?: string;
  formVisible: boolean;
  detailVisible: boolean;
  /** 是否显示"新增行"按钮（inline 子表在表单模式有效） */
  addRowVisible?: boolean;
  /** 是否显示"导入"按钮（inline 子表在表单模式有效） */
  importVisible?: boolean;
  /** 可选的默认行摘要，完全由配置决定显示位置与字段 */
  summary?: {
    section: string;
    title: string;
    flagField: string;
    flagValue: string | number | boolean;
    fields: string[];
    columns?: number;
  };
  /** 通用数据行为；auditLog 表示保存主表时自动生成字段变更日志 */
  behavior?: 'auditLog';
  minRows?: number;
  columns: SubtableColumnConfig[];
}

export interface ObjectLayout {
  searchColumns: number;
  formColumns: number;
  detailColumns: number;
  tableDensity: 'compact' | 'middle' | 'large';
}

export interface ObjectPageConfig {
  title: string;
  sections: string[];
  actions: string[];
  /** 子表布局：flat=平铺（默认）；tabs=页签 */
  subtableLayout?: 'flat' | 'tabs';
}

export interface CustomToolbarAction {
  key: string;
  label: string;
  icon?: string;
  /** 是否需要勾选记录后才可用 */
  requireSelection?: boolean;
  /** 提示信息 */
  tooltip?: string;
}

export interface ListPageConfig {
  title: string;
  searchFields: string[];
  defaultSearchCount: number;
  columns: string[];
  rowActions: string[];
  toolbarActions: string[];
  /** 自定义工具栏按钮（如生成对账单、发送短信） */
  customToolbarActions?: CustomToolbarAction[];
  pageSize: number;
}

export interface HierarchyConfig {
  enabled: boolean;
  /** 树节点显示字段 */
  titleField: string;
  /** 父节点标识字段 */
  parentField: string;
  /** 层级字段（可选，用于排序或过滤） */
  levelField?: string;
  /** 是否叶子节点字段（可选） */
  leafField?: string;
}

export interface ObjectConfig {
  key: string;
  label: string;
  singularLabel: string;
  entity: string;
  icon: string;
  codeField: string;
  statusField: string;
  sections: SectionConfig[];
  fields: FieldConfig[];
  subtables?: SubtableConfig[];
  layout: ObjectLayout;
  pages: {
    list: ListPageConfig;
    create: ObjectPageConfig;
    edit: ObjectPageConfig;
    detail: ObjectPageConfig;
  };
  codeRule: {
    prefix: string;
    datePattern: string;
    sequenceLength: number;
  };
  /** 列表页树形层级配置（仅产品管理等需要层次结构的对象使用） */
  hierarchy?: HierarchyConfig;
}

export interface SystemConfig {
  meta: {
    id: string;
    name: string;
    version: string;
    description: string;
    generatedAt: string;
    regenerationHint: string;
    /** 部门名称到缩写的映射（用于自动生成项目组别缩写等） */
    orgAbbreviations?: Record<string, string>;
  };
  theme: {
    reference: string;
    primaryColor: string;
    primaryDark: string;
    pageBackground: string;
    headerHeight: number;
    tabBarHeight: number;
    sidebarWidth: number;
    borderRadius: number;
    fontSize: number;
    fontFamily: string;
  };
  navigation: {
    home: { key: string; label: string; icon: string };
    /** 分组导航（老模式）：每个分组下可含对象 key 或二级菜单对象 */
    groups?: Array<{
      key: string;
      label: string;
      children: Array<string | { key: string; label: string; children: string[] }>;
      hideFlowStrip?: boolean;
    }>;
    /** 一级平铺导航（新模式）：直接列出对象 key */
    flat?: string[];
  };
  flow: string[];
  dashboard: {
    title: string;
    shortcuts: string[];
    recentObjects: string[];
    kpis: Array<{ key: string; label: string; value: number; unit: string }>;
    todos?: {
      title: string;
      subtitle: string;
      items: Array<{
        key: string;
        title: string;
        objectKey: string;
        recordId?: string;
        businessCode: string;
        category: string;
        priority: '紧急' | '高' | '普通' | string;
        status: string;
        owner: string;
        dueDate: string;
      }>;
    };
  };
  objects: ObjectConfig[];
}

export type RecordData = Record<string, unknown> & { id: string };
export type DemoData = Record<string, RecordData[]>;

export interface VersionSnapshot {
  id: string;
  version: string;
  name: string;
  description: string;
  createdAt: string;
  source: 'baseline' | 'manual' | 'imported';
  config: SystemConfig;
  data: DemoData;
}

export type PageMode = 'list' | 'create' | 'edit' | 'detail';

export interface PageState {
  objectKey: string;
  mode: PageMode;
  recordId?: string;
}
