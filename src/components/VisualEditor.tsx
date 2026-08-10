import {
  CloudDownloadOutlined,
  DeleteOutlined,
  EditOutlined,
  HolderOutlined,
  PlusOutlined,
  ReloadOutlined,
  UploadOutlined,
} from '@ant-design/icons';
import { Button, Divider, Drawer, Form, Input, InputNumber, message, Modal, Popconfirm, Select, Space, Switch, Tabs, Tag, Tooltip } from 'antd';
import { useEffect, useRef, useState } from 'react';
import { useDrag, useDrop } from 'react-dnd';
import type { FieldConfig, FieldType, ObjectConfig, SubtableConfig, SystemConfig } from '../types';
import { exportFieldsExcel, exportPageDesign, exportSystemJson } from '../utils/exporters';

const FIELD_TYPES: Array<{ value: FieldType; label: string }> = [
  { value: 'text', label: '单行文本' },
  { value: 'textarea', label: '多行文本' },
  { value: 'number', label: '整数' },
  { value: 'money', label: '金额' },
  { value: 'percent', label: '百分比' },
  { value: 'select', label: '下拉选择' },
  { value: 'orgPicker', label: 'DHR组织选择' },
  { value: 'employeePicker', label: '员工选择' },
  { value: 'pricePicker', label: '价格表选择' },
  { value: 'date', label: '日期' },
  { value: 'month', label: '月份' },
  { value: 'datetime', label: '日期时间' },
  { value: 'switch', label: '开关' },
];

const TOOLBAR_ACTIONS: Array<{ key: string; label: string }> = [
  { key: 'create', label: '新增' },
  { key: 'import', label: '导入' },
  { key: 'export', label: '导出' },
  { key: 'restore', label: '恢复演示数据' },
  { key: 'batch', label: '批量操作' },
];

const ROW_ACTIONS: Array<{ key: string; label: string }> = [
  { key: 'detail', label: '查看' },
  { key: 'edit', label: '编辑' },
  { key: 'more', label: '更多操作' },
];

const CUSTOM_TOOLBAR_ACTIONS: Array<{ key: string; label: string; tooltip?: string }> = [
  { key: 'generateSettlement', label: '生成对账单', tooltip: '勾选工单后批量生成对账单' },
  { key: 'sendCustomerSms', label: '发送客户短信', tooltip: '勾选账单后发送短信并服务打分' },
];

interface FieldRowProps {
  field: FieldConfig;
  index: number;
  sectionLabel: string;
  move: (from: number, to: number) => void;
  edit: (field: FieldConfig) => void;
  remove: (field: FieldConfig) => void;
}

function DraggableField({ field, index, sectionLabel, move, edit, remove }: FieldRowProps) {
  const ref = useRef<HTMLDivElement>(null);
  const [{ dragging }, drag] = useDrag(() => ({ type: 'CONFIG_FIELD', item: { index }, collect: (monitor) => ({ dragging: monitor.isDragging() }) }), [index]);
  const [, drop] = useDrop<{ index: number }>({
    accept: 'CONFIG_FIELD',
    hover(item, monitor) {
      if (!ref.current || item.index === index) return;
      const box = ref.current.getBoundingClientRect();
      const middle = (box.bottom - box.top) / 2;
      const offset = monitor.getClientOffset();
      if (!offset) return;
      const y = offset.y - box.top;
      if ((item.index < index && y < middle) || (item.index > index && y > middle)) return;
      move(item.index, index);
      item.index = index;
    },
  });
  drag(drop(ref));
  return (
    <div ref={ref} className="editor-field-row" style={{ opacity: dragging ? 0.35 : 1 }}>
      <HolderOutlined className="drag-handle" />
      <div className="editor-field-main">
        <strong>{field.label}</strong>
        <span>{field.key} · {FIELD_TYPES.find((item) => item.value === field.type)?.label || field.type}</span>
      </div>
      <Tag>{sectionLabel}</Tag>
      <Tooltip title="编辑字段"><Button type="text" size="small" icon={<EditOutlined />} onClick={() => edit(field)} /></Tooltip>
      <Popconfirm title={`确认删除“${field.label}”？`} onConfirm={() => remove(field)} okText="删除" cancelText="取消">
        <Tooltip title="删除字段"><Button danger type="text" size="small" icon={<DeleteOutlined />} /></Tooltip>
      </Popconfirm>
    </div>
  );
}

interface Props {
  open: boolean;
  config: SystemConfig;
  currentObjectKey: string;
  onClose: () => void;
  onChange: (config: SystemConfig) => void;
  onReset: () => void;
}

type FieldFormValue = Omit<FieldConfig, 'order' | 'options'> & { optionsText?: string };

export function VisualEditor({ open, config, currentObjectKey, onClose, onChange, onReset }: Props) {
  const [objectKey, setObjectKey] = useState(currentObjectKey);
  const [fieldModal, setFieldModal] = useState(false);
  const [editingKey, setEditingKey] = useState<string>();
  const [form] = Form.useForm<FieldFormValue>();
  const fileRef = useRef<HTMLInputElement>(null);
  const object = config.objects.find((item) => item.key === objectKey) || config.objects[0];

  useEffect(() => {
    if (open && currentObjectKey) setObjectKey(currentObjectKey);
  }, [currentObjectKey, open]);

  const updateObject = (updater: (item: ObjectConfig) => ObjectConfig) => {
    onChange({ ...config, objects: config.objects.map((item) => item.key === object.key ? updater(structuredClone(item)) : item) });
  };

  const updateSubtable = (subtableKey: string, updater: (subtable: SubtableConfig) => SubtableConfig) => updateObject((next) => {
    next.subtables = (next.subtables || []).map((subtable) => subtable.key === subtableKey ? updater(subtable) : subtable);
    return next;
  });

  const openField = (field?: FieldConfig) => {
    setEditingKey(field?.key);
    if (field) {
      form.setFieldsValue({ ...field, optionsText: (field.options || []).join('\n') });
    } else {
      form.resetFields();
      const nextNumber = object.fields.length + 1;
      form.setFieldsValue({
        key: `custom_field_${nextNumber}`,
        label: `自定义字段${nextNumber}`,
        type: 'text',
        section: object.sections[0]?.key,
        requiredMode: '选填', required: false, readonly: false, visible: true,
        searchVisible: false, listVisible: false, formVisible: true, detailVisible: true,
        width: 130, span: 1, description: '',
      });
    }
    setFieldModal(true);
  };

  const saveField = async () => {
    const values = await form.validateFields();
    const duplicate = object.fields.some((field) => field.key === values.key && field.key !== editingKey);
    if (duplicate) {
      message.error('字段编码已存在，请更换');
      return;
    }
    updateObject((next) => {
      const normalized: FieldConfig = {
        ...values,
        order: editingKey ? next.fields.find((field) => field.key === editingKey)?.order || next.fields.length + 1 : next.fields.length + 1,
        options: (values.optionsText || '').split(/\n|,|，/).map((item) => item.trim()).filter(Boolean),
      };
      delete (normalized as FieldConfig & { optionsText?: string }).optionsText;
      if (editingKey) {
        next.fields = next.fields.map((field) => field.key === editingKey ? normalized : field);
        const replace = (keys: string[]) => keys.map((key) => key === editingKey ? normalized.key : key);
        next.pages.list.columns = normalized.listVisible ? Array.from(new Set([...replace(next.pages.list.columns), normalized.key])) : replace(next.pages.list.columns).filter((key) => key !== normalized.key);
        next.pages.list.searchFields = normalized.searchVisible ? Array.from(new Set([...replace(next.pages.list.searchFields), normalized.key])) : replace(next.pages.list.searchFields).filter((key) => key !== normalized.key);
      } else {
        next.fields.push(normalized);
        if (normalized.listVisible) next.pages.list.columns.push(normalized.key);
        if (normalized.searchVisible) next.pages.list.searchFields.push(normalized.key);
      }
      return next;
    });
    setFieldModal(false);
    message.success(editingKey ? '字段配置已更新' : '字段已新增');
  };

  const removeField = (field: FieldConfig) => updateObject((next) => {
    next.fields = next.fields.filter((item) => item.key !== field.key).map((item, index) => ({ ...item, order: index + 1 }));
    next.pages.list.columns = next.pages.list.columns.filter((key) => key !== field.key);
    next.pages.list.searchFields = next.pages.list.searchFields.filter((key) => key !== field.key);
    return next;
  });

  const moveField = (from: number, to: number) => updateObject((next) => {
    const ordered = next.fields.slice().sort((a, b) => a.order - b.order);
    const [moved] = ordered.splice(from, 1);
    ordered.splice(to, 0, moved);
    next.fields = ordered.map((field, index) => ({ ...field, order: index + 1 }));
    next.pages.list.columns = next.fields.filter((field) => field.visible && field.listVisible).map((field) => field.key);
    next.pages.list.searchFields = next.fields.filter((field) => field.visible && field.searchVisible).map((field) => field.key);
    return next;
  });

  const importJson = async (file?: File) => {
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text()) as SystemConfig;
      if (!parsed.meta?.id || !Array.isArray(parsed.objects) || !parsed.theme) throw new Error('invalid');
      onChange(parsed);
      setObjectKey(parsed.objects[0]?.key || '');
      message.success('系统配置已导入，页面已自动更新');
    } catch {
      message.error('无法导入：请选择本系统导出的有效 JSON 配置');
    } finally {
      if (fileRef.current) fileRef.current.value = '';
    }
  };

  return (
    <>
      <Drawer open={open} onClose={onClose} width={540} title={<div><strong>页面可视化编辑</strong><small> 配置实时生效并保存在浏览器</small></div>} extra={<Button type="primary" onClick={onClose}>完成</Button>} className="visual-editor">
        <div className="editor-object-select">
          <label>正在编辑对象</label>
          <Select value={object.key} onChange={setObjectKey} options={config.objects.map((item) => ({ value: item.key, label: item.label }))} />
        </div>
        <Tabs items={[
          {
            key: 'fields', label: `字段（${object.fields.length}）`, children: <>
              <div className="editor-toolbar"><span>拖动左侧手柄调整字段顺序</span><Button type="primary" size="small" icon={<PlusOutlined />} onClick={() => openField()}>新增字段</Button></div>
              <div className="editor-field-list">
                {object.fields.slice().sort((a, b) => a.order - b.order).map((field, index) => <DraggableField key={field.key} field={field} index={index} sectionLabel={object.sections.find((section) => section.key === field.section)?.label || field.section} move={moveField} edit={openField} remove={removeField} />)}
              </div>
            </>,
          },
          {
            key: 'layout', label: '布局', children: <div className="layout-editor">
              <h4>页面栅格</h4>
              <div className="layout-setting"><span>查询区每行字段数</span><Select value={object.layout.searchColumns} options={[2, 3, 4].map((value) => ({ value, label: `${value} 列` }))} onChange={(value) => updateObject((next) => ({ ...next, layout: { ...next.layout, searchColumns: value } }))} /></div>
              <div className="layout-setting"><span>新增/编辑每行字段数</span><Select value={object.layout.formColumns} options={[1, 2, 3, 4].map((value) => ({ value, label: `${value} 列` }))} onChange={(value) => updateObject((next) => ({ ...next, layout: { ...next.layout, formColumns: value } }))} /></div>
              <div className="layout-setting"><span>详情页每行字段数</span><Select value={object.layout.detailColumns} options={[1, 2, 3, 4].map((value) => ({ value, label: `${value} 列` }))} onChange={(value) => updateObject((next) => ({ ...next, layout: { ...next.layout, detailColumns: value } }))} /></div>
              <div className="layout-setting"><span>列表密度</span><Select value={object.layout.tableDensity} options={[{ value: 'compact', label: '紧凑' }, { value: 'middle', label: '标准' }, { value: 'large', label: '宽松' }]} onChange={(value) => updateObject((next) => ({ ...next, layout: { ...next.layout, tableDensity: value } }))} /></div>
              <Divider />
              <h4>页面分区名称</h4>
              {object.sections.map((section) => <div className="layout-setting" key={section.key}><span>{section.key}</span><Input value={section.label} onChange={(event) => updateObject((next) => ({ ...next, sections: next.sections.map((item) => item.key === section.key ? { ...item, label: event.target.value } : item) }))} /></div>)}
            </div>,
          },
          {
            key: 'subtables', label: `子表（${object.subtables?.length || 0}）`, children: <div className="subtable-editor-panel">
              {!object.subtables?.length && <p className="editor-empty">当前对象未配置明细子表。</p>}
              {(object.subtables || []).map((subtable) => <div className="subtable-config-card" key={subtable.key}>
                <div className="subtable-config-title"><Input value={subtable.label} onChange={(event) => updateSubtable(subtable.key, (next) => ({ ...next, label: event.target.value }))} /><Tag>{subtable.key}</Tag></div>
                <div className="subtable-config-actions" style={{ marginBottom: 12 }}>
                  <Form.Item label="新增行按钮" style={{ marginBottom: 0 }}><Switch checked={subtable.addRowVisible !== false} onChange={(checked) => updateSubtable(subtable.key, (next) => ({ ...next, addRowVisible: checked }))} checkedChildren="显示" unCheckedChildren="隐藏" /></Form.Item>
                  <Form.Item label="导入按钮" style={{ marginBottom: 0 }}><Switch checked={subtable.importVisible !== false} onChange={(checked) => updateSubtable(subtable.key, (next) => ({ ...next, importVisible: checked }))} checkedChildren="显示" unCheckedChildren="隐藏" /></Form.Item>
                </div>
                <div className="subtable-config-head"><span>字段名称</span><span>字段编码</span><span>类型</span><span>宽度</span><span /></div>
                {subtable.columns.map((column) => <div className="subtable-config-row" key={column.key}>
                  <Input value={column.label} onChange={(event) => updateSubtable(subtable.key, (next) => ({ ...next, columns: next.columns.map((item) => item.key === column.key ? { ...item, label: event.target.value } : item) }))} />
                  <Input value={column.key} onChange={(event) => updateSubtable(subtable.key, (next) => ({ ...next, columns: next.columns.map((item) => item.key === column.key ? { ...item, key: event.target.value } : item) }))} />
                  <Select value={column.type} options={FIELD_TYPES} onChange={(value) => updateSubtable(subtable.key, (next) => ({ ...next, columns: next.columns.map((item) => item.key === column.key ? { ...item, type: value } : item) }))} />
                  <InputNumber value={column.width} min={70} max={360} onChange={(value) => updateSubtable(subtable.key, (next) => ({ ...next, columns: next.columns.map((item) => item.key === column.key ? { ...item, width: value || 120 } : item) }))} />
                  <Popconfirm title={`确认删除“${column.label}”？`} onConfirm={() => updateSubtable(subtable.key, (next) => ({ ...next, columns: next.columns.filter((item) => item.key !== column.key) }))}><Button danger type="text" icon={<DeleteOutlined />} /></Popconfirm>
                </div>)}
                <Button block type="dashed" icon={<PlusOutlined />} onClick={() => updateSubtable(subtable.key, (next) => ({ ...next, columns: [...next.columns, { key: `custom_column_${next.columns.length + 1}`, label: `自定义列${next.columns.length + 1}`, type: 'text', width: 130, required: false, readonly: false, options: [] }] }))}>新增子表字段</Button>
              </div>)}
            </div>,
          },
          {
            key: 'buttons', label: '按钮', children: <div className="layout-editor">
              <h4>列表页工具栏按钮</h4>
              {TOOLBAR_ACTIONS.map((action) => <div className="layout-setting" key={action.key}>
                <span>{action.label}</span>
                <Switch checked={object.pages.list.toolbarActions.includes(action.key)} onChange={(checked) => updateObject((next) => {
                  const actions = new Set(next.pages.list.toolbarActions);
                  if (checked) actions.add(action.key); else actions.delete(action.key);
                  next.pages.list.toolbarActions = Array.from(actions);
                  return next;
                })} checkedChildren="显示" unCheckedChildren="隐藏" />
              </div>)}
              <Divider />
              <h4>自定义工具栏按钮</h4>
              {CUSTOM_TOOLBAR_ACTIONS.map((action) => {
                const exists = (object.pages.list.customToolbarActions || []).some((item) => item.key === action.key);
                return <div className="layout-setting" key={action.key}>
                  <Tooltip title={action.tooltip}><span>{action.label}</span></Tooltip>
                  <Switch checked={exists} onChange={(checked) => updateObject((next) => {
                    const current = next.pages.list.customToolbarActions || [];
                    next.pages.list.customToolbarActions = checked
                      ? [...current, { key: action.key, label: action.label, requireSelection: true }]
                      : current.filter((item) => item.key !== action.key);
                    return next;
                  })} checkedChildren="显示" unCheckedChildren="隐藏" />
                </div>;
              })}
              <Divider />
              <h4>列表页行操作按钮</h4>
              {ROW_ACTIONS.map((action) => <div className="layout-setting" key={action.key}>
                <span>{action.label}</span>
                <Switch checked={object.pages.list.rowActions.includes(action.key)} onChange={(checked) => updateObject((next) => {
                  const actions = new Set(next.pages.list.rowActions);
                  if (checked) actions.add(action.key); else actions.delete(action.key);
                  next.pages.list.rowActions = Array.from(actions);
                  return next;
                })} checkedChildren="显示" unCheckedChildren="隐藏" />
              </div>)}
              <Divider />
              <h4>客户360子表布局</h4>
              <div className="layout-setting"><span>子表展示方式</span><Select value={object.pages.detail.subtableLayout || 'flat'} options={[{ value: 'flat', label: '平铺' }, { value: 'tabs', label: '页签' }]} onChange={(value) => updateObject((next) => { next.pages.detail.subtableLayout = value; return next; })} /></div>
            </div>,
          },
          {
            key: 'export', label: '导入与导出', children: <div className="export-panel">
              <h4>导出当前设计</h4>
              <p>三种文件均基于当前实时配置生成，可以单独交付，也可以再次提供给 Codex 继续生成。</p>
              <Button block icon={<CloudDownloadOutlined />} onClick={() => exportSystemJson(config)}>导出 JSON 系统配置</Button>
              <Button block icon={<CloudDownloadOutlined />} onClick={() => exportFieldsExcel(config)}>导出 Excel 字段清单</Button>
              <Button block icon={<CloudDownloadOutlined />} onClick={() => exportPageDesign(config)}>导出页面设计说明</Button>
              <Divider />
              <h4>导入与恢复</h4>
              <input ref={fileRef} hidden type="file" accept="application/json,.json" onChange={(event) => importJson(event.target.files?.[0])} />
              <Button block icon={<UploadOutlined />} onClick={() => fileRef.current?.click()}>导入 JSON 并重新生成页面</Button>
              <Popconfirm title="恢复后会覆盖当前页面配置，确认继续？" onConfirm={onReset} okText="恢复" cancelText="取消"><Button block danger icon={<ReloadOutlined />}>恢复初始系统配置</Button></Popconfirm>
            </div>,
          },
        ]} />
      </Drawer>

      <Modal open={fieldModal} title={editingKey ? '编辑字段' : '新增字段'} onCancel={() => setFieldModal(false)} onOk={saveField} okText="保存配置" cancelText="取消" width={720} destroyOnHidden>
        <Form form={form} layout="vertical" className="field-config-form">
          <div className="field-config-grid">
            <Form.Item name="label" label="字段名称" rules={[{ required: true, message: '请输入字段名称' }]}><Input /></Form.Item>
            <Form.Item name="key" label="字段编码" rules={[{ required: true }, { pattern: /^[A-Za-z][A-Za-z0-9_]*$/, message: '以字母开头，仅使用字母、数字和下划线' }]}><Input /></Form.Item>
            <Form.Item name="type" label="字段类型" rules={[{ required: true }]}><Select options={FIELD_TYPES} /></Form.Item>
            <Form.Item name="section" label="所属分区" rules={[{ required: true }]}><Select options={object.sections.map((section) => ({ value: section.key, label: section.label }))} /></Form.Item>
            <Form.Item name="requiredMode" label="填写规则"><Select options={['必填', '选填', '自动'].map((value) => ({ value, label: value }))} onChange={(value) => form.setFieldValue('required', value === '必填')} /></Form.Item>
            <Form.Item name="width" label="列表宽度（像素）"><InputNumber min={80} max={400} /></Form.Item>
            <Form.Item name="span" label="表单跨列"><Select options={[1, 2, 3, 4].map((value) => ({ value, label: `${value} 列` }))} /></Form.Item>
            <Form.Item name="readonly" label="只读字段" valuePropName="checked"><Switch /></Form.Item>
          </div>
          <Form.Item name="optionsText" label="下拉选项（每行一项，仅下拉选择字段使用）"><Input.TextArea rows={3} placeholder={'待提交\n审批中\n已完成'} /></Form.Item>
          <Form.Item label="页面显示位置">
            <Space wrap size="large">
              <Form.Item name="visible" valuePropName="checked" noStyle><Switch checkedChildren="字段启用" unCheckedChildren="字段停用" /></Form.Item>
              <Form.Item name="searchVisible" valuePropName="checked" noStyle><Switch checkedChildren="查询显示" unCheckedChildren="查询隐藏" /></Form.Item>
              <Form.Item name="listVisible" valuePropName="checked" noStyle><Switch checkedChildren="列表显示" unCheckedChildren="列表隐藏" /></Form.Item>
              <Form.Item name="formVisible" valuePropName="checked" noStyle><Switch checkedChildren="表单显示" unCheckedChildren="表单隐藏" /></Form.Item>
              <Form.Item name="detailVisible" valuePropName="checked" noStyle><Switch checkedChildren="详情显示" unCheckedChildren="详情隐藏" /></Form.Item>
            </Space>
          </Form.Item>
          <Form.Item name="description" label="字段说明"><Input.TextArea rows={2} /></Form.Item>
          <Form.Item name="required" hidden valuePropName="checked"><Switch /></Form.Item>
        </Form>
      </Modal>
    </>
  );
}
