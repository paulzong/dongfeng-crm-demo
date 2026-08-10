import { Button, Input, InputNumber, Modal, Select, Switch, Table } from 'antd';
import { SearchOutlined, UserOutlined, TagOutlined } from '@ant-design/icons';
import type { FieldConfig, DemoData } from '../types';
import { useState } from 'react';

interface Props {
  field: FieldConfig;
  disabled?: boolean;
  value?: unknown;
  checked?: boolean;
  onChange?: (value: unknown) => void;
  allData?: DemoData;
}

function OrgPickerField({ field, disabled, value, onChange }: { field: FieldConfig; disabled?: boolean; value?: string; onChange?: (value: unknown) => void }) {
  const [open, setOpen] = useState(false);
  const [keyword, setKeyword] = useState('');
  const options = field.options || [];
  const filtered = keyword.trim() ? options.filter((item) => item.toLowerCase().includes(keyword.toLowerCase())) : options;
  return (
    <>
      <Input
        value={value}
        onChange={onChange}
        disabled={disabled}
        placeholder={disabled ? '系统自动生成' : '外部客户可直接输入名称，内部客户请点击右侧按钮从DHR选择'}
        addonAfter={<Button type="text" size="small" icon={<SearchOutlined />} disabled={disabled} onClick={() => setOpen(true)}>DHR选择</Button>}
      />
      <Modal
        open={open}
        title={`选择${field.label}（DHR组织主数据）`}
        width={680}
        onCancel={() => setOpen(false)}
        onOk={() => setOpen(false)}
        okText="关闭"
        cancelButtonProps={{ style: { display: 'none' } }}
        destroyOnHidden
      >
        <p className="org-picker-tip">{field.description || '请从DHR组织主数据中选择内部客户；外部客户请直接关闭并在输入框中填写。'}</p>
        <Input
          placeholder="搜索组织名称/编码"
          value={keyword}
          onChange={(event) => setKeyword(event.target.value)}
          prefix={<SearchOutlined />}
          style={{ marginBottom: 12 }}
          allowClear
        />
        <Table
          size="small"
          rowKey={(row) => row.name}
          columns={[{ title: '组织名称', dataIndex: 'name', ellipsis: true }]}
          dataSource={filtered.map((name) => ({ name }))}
          pagination={false}
          scroll={{ y: 320 }}
          onRow={(row) => ({
            onClick: () => { onChange?.(row.name); setOpen(false); },
            style: { cursor: 'pointer' },
          })}
        />
      </Modal>
    </>
  );
}

function PricePickerField({ field, disabled, value, onChange, allData }: { field: FieldConfig; disabled?: boolean; value?: string; onChange?: (value: unknown) => void; allData?: DemoData }) {
  const [open, setOpen] = useState(false);
  const [keyword, setKeyword] = useState('');
  const prices = allData?.prices || [];
  const filtered = keyword.trim()
    ? prices.filter((row) =>
        String(row.price_code || '').toLowerCase().includes(keyword.toLowerCase()) ||
        String(row.price_name || '').toLowerCase().includes(keyword.toLowerCase()) ||
        String(row.price_description || '').toLowerCase().includes(keyword.toLowerCase())
      )
    : prices;
  return (
    <>
      <Input
        value={value}
        onChange={onChange}
        disabled={disabled}
        placeholder={disabled ? '系统自动生成' : `请选择${field.label}`}
        addonAfter={<Button type="text" size="small" icon={<TagOutlined />} disabled={disabled} onClick={() => setOpen(true)}>选择</Button>}
      />
      <Modal
        open={open}
        title={`选择${field.label}`}
        width={880}
        onCancel={() => setOpen(false)}
        onOk={() => setOpen(false)}
        okText="关闭"
        cancelButtonProps={{ style: { display: 'none' } }}
        destroyOnHidden
      >
        <Input
          placeholder="搜索价格表编码/名称/描述"
          value={keyword}
          onChange={(event) => setKeyword(event.target.value)}
          prefix={<SearchOutlined />}
          style={{ marginBottom: 12 }}
          allowClear
        />
        <Table
          size="small"
          rowKey={(row) => String(row.price_code || row.id || row.price_name)}
          columns={[
            { title: '价格表编码', dataIndex: 'price_code', width: 120, ellipsis: true },
            { title: '价格表名称', dataIndex: 'price_name', width: 140, ellipsis: true },
            { title: '价格类型', dataIndex: 'price_type', width: 100 },
            { title: '有效期开始', dataIndex: 'effective_start_date', width: 120 },
            { title: '有效期结束', dataIndex: 'effective_end_date', width: 120 },
            { title: '状态', dataIndex: 'price_status', width: 90 },
            { title: '价格表描述', dataIndex: 'price_description', ellipsis: true },
          ]}
          dataSource={filtered}
          pagination={false}
          scroll={{ y: 320 }}
          onRow={(row) => ({
            onClick: () => { onChange?.(row.price_description || row.price_name || row.price_code); setOpen(false); },
            style: { cursor: 'pointer' },
          })}
        />
      </Modal>
    </>
  );
}

function EmployeePickerField({ field, disabled, value, onChange }: { field: FieldConfig; disabled?: boolean; value?: string; onChange?: (value: unknown) => void }) {
  const [open, setOpen] = useState(false);
  const [keyword, setKeyword] = useState('');
  const options = field.options || [];
  const filtered = keyword.trim() ? options.filter((item) => item.toLowerCase().includes(keyword.toLowerCase())) : options;
  return (
    <>
      <Input
        value={value}
        onChange={onChange}
        disabled={disabled}
        placeholder={disabled ? '系统自动生成' : `请选择${field.label}`}
        addonAfter={<Button type="text" size="small" icon={<UserOutlined />} disabled={disabled} onClick={() => setOpen(true)}>选择</Button>}
      />
      <Modal
        open={open}
        title={`选择${field.label}`}
        width={680}
        onCancel={() => setOpen(false)}
        onOk={() => setOpen(false)}
        okText="关闭"
        cancelButtonProps={{ style: { display: 'none' } }}
        destroyOnHidden
      >
        <Input
          placeholder="搜索员工姓名/工号"
          value={keyword}
          onChange={(event) => setKeyword(event.target.value)}
          prefix={<SearchOutlined />}
          style={{ marginBottom: 12 }}
          allowClear
        />
        <Table
          size="small"
          rowKey={(row) => row.name}
          columns={[{ title: '员工姓名', dataIndex: 'name', ellipsis: true }]}
          dataSource={filtered.map((name) => ({ name }))}
          pagination={false}
          scroll={{ y: 320 }}
          onRow={(row) => ({
            onClick: () => { onChange?.(row.name); setOpen(false); },
            style: { cursor: 'pointer' },
          })}
        />
      </Modal>
    </>
  );
}

export function FieldControl({ field, disabled, value, checked, onChange, allData }: Props) {
  const placeholder = field.readonly ? '系统自动生成' : `请输入${field.label}`;
  if (field.type === 'select') {
    return <Select value={value as string | undefined} onChange={onChange} allowClear disabled={disabled || field.readonly} placeholder={`请选择${field.label}`} options={(field.options || []).map((option) => ({ value: option, label: option }))} />;
  }
  if (field.type === 'number' || field.type === 'money' || field.type === 'percent') {
    return <InputNumber value={value as number | null | undefined} onChange={onChange} disabled={disabled || field.readonly} min={0} precision={field.type === 'number' ? 0 : 2} controls={false} placeholder={placeholder} addonAfter={field.type === 'percent' ? '%' : undefined} />;
  }
  if (field.type === 'switch') {
    return <Switch checked={checked} onChange={onChange} disabled={disabled || field.readonly} checkedChildren="是" unCheckedChildren="否" />;
  }
  if (field.type === 'textarea') {
    return <Input.TextArea value={value as string | undefined} onChange={onChange} disabled={disabled || field.readonly} placeholder={placeholder} rows={3} />;
  }
  if (field.type === 'orgPicker') {
    return <OrgPickerField field={field} disabled={disabled || field.readonly} value={value as string | undefined} onChange={onChange} />;
  }
  if (field.type === 'employeePicker') {
    return <EmployeePickerField field={field} disabled={disabled || field.readonly} value={value as string | undefined} onChange={onChange} />;
  }
  if (field.type === 'pricePicker') {
    return <PricePickerField field={field} disabled={disabled || field.readonly} value={value as string | undefined} onChange={onChange} allData={allData} />;
  }
  if (field.type === 'date') {
    return <Input value={value as string | undefined} onChange={onChange} type="date" disabled={disabled || field.readonly} />;
  }
  if (field.type === 'month') {
    return <Input value={value as string | undefined} onChange={onChange} type="month" disabled={disabled || field.readonly} />;
  }
  if (field.type === 'datetime') {
    return <Input value={value as string | undefined} onChange={onChange} type="datetime-local" disabled={disabled || field.readonly} />;
  }
  return <Input value={value as string | undefined} onChange={onChange} disabled={disabled || field.readonly} placeholder={placeholder} />;
}
