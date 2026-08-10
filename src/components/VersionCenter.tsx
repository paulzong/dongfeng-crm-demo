import { CloudDownloadOutlined, DeleteOutlined, HistoryOutlined, ImportOutlined, RollbackOutlined, SaveOutlined } from '@ant-design/icons';
import { Alert, Button, Form, Input, message, Modal, Popconfirm, Space, Table, Tag } from 'antd';
import type { ColumnsType } from 'antd/es/table';
import { useEffect, useRef } from 'react';
import type { VersionSnapshot } from '../types';
import { exportVersionArchive, exportVersionSnapshot } from '../utils/exporters';

interface SaveVersionValue {
  version: string;
  name: string;
  description: string;
}

interface Props {
  open: boolean;
  currentVersion: string;
  systemName: string;
  versions: VersionSnapshot[];
  onClose: () => void;
  onSave: (values: SaveVersionValue) => boolean;
  onRestore: (snapshot: VersionSnapshot) => void;
  onDelete: (snapshot: VersionSnapshot) => void;
  onImport: (snapshots: VersionSnapshot[]) => void;
}

const nextVersion = (current: string) => {
  const match = current.match(/^(\d+)\.(\d+)\.(\d+)$/);
  return match ? `${match[1]}.${match[2]}.${Number(match[3]) + 1}` : `${current}-1`;
};

const validSnapshot = (value: unknown): value is VersionSnapshot => {
  if (!value || typeof value !== 'object') return false;
  const item = value as Partial<VersionSnapshot>;
  return Boolean(item.id && item.version && item.name && item.config?.meta?.id && item.data && item.createdAt);
};

export function VersionCenter({ open, currentVersion, systemName, versions, onClose, onSave, onRestore, onDelete, onImport }: Props) {
  const [form] = Form.useForm<SaveVersionValue>();
  const fileRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (open) form.setFieldsValue({ version: nextVersion(currentVersion), name: '调整版本', description: '' });
  }, [currentVersion, form, open]);

  const importVersions = async (file?: File) => {
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text()) as { packageType?: string; snapshot?: unknown; versions?: unknown[] };
      const candidates = parsed.packageType === 'df-crm-version'
        ? [parsed.snapshot]
        : ['df-crm-version-archive', 'dongfeng-sales-receipt-crm-full'].includes(parsed.packageType || '')
          ? parsed.versions || []
          : [];
      const snapshots = candidates.filter(validSnapshot);
      if (!snapshots.length) throw new Error('invalid');
      onImport(snapshots);
      message.success(`已导入 ${snapshots.length} 个历史版本`);
    } catch {
      message.error('请选择从版本管理中心导出的有效 JSON 版本文件');
    } finally {
      if (fileRef.current) fileRef.current.value = '';
    }
  };

  const columns: ColumnsType<VersionSnapshot> = [
    {
      title: '版本号', dataIndex: 'version', width: 105,
      render: (value: string, snapshot) => <Space size={5}><strong>{value}</strong>{snapshot.version === currentVersion && <Tag color="blue">当前</Tag>}</Space>,
    },
    { title: '版本名称', dataIndex: 'name', width: 145, ellipsis: true },
    { title: '修改说明', dataIndex: 'description', ellipsis: true, render: (value: string) => value || '—' },
    { title: '保存时间', dataIndex: 'createdAt', width: 165, render: (value: string) => new Date(value).toLocaleString('zh-CN', { hour12: false }) },
    { title: '对象/数据', width: 105, render: (_, snapshot) => `${snapshot.config.objects.length} / ${Object.values(snapshot.data).reduce((total, rows) => total + rows.length, 0)}` },
    { title: '来源', dataIndex: 'source', width: 80, render: (value: VersionSnapshot['source']) => ({ baseline: '基线', manual: '手动', imported: '导入' }[value]) },
    {
      title: '操作', width: 210, fixed: 'right',
      render: (_, snapshot) => <Space size={1}>
        <Popconfirm title={`恢复到 ${snapshot.version}？`} description="当前未保存为版本的调整会被覆盖。" onConfirm={() => onRestore(snapshot)} okText="恢复" cancelText="取消">
          <Button type="link" size="small" icon={<RollbackOutlined />}>恢复</Button>
        </Popconfirm>
        <Button type="link" size="small" icon={<CloudDownloadOutlined />} onClick={() => exportVersionSnapshot(snapshot)}>导出</Button>
        <Popconfirm title={`删除版本 ${snapshot.version}？`} onConfirm={() => onDelete(snapshot)} okText="删除" cancelText="取消" disabled={snapshot.source === 'baseline'}>
          <Button danger type="link" size="small" icon={<DeleteOutlined />} disabled={snapshot.source === 'baseline'}>删除</Button>
        </Popconfirm>
      </Space>,
    },
  ];

  return (
    <Modal open={open} title={<Space><HistoryOutlined /><span>版本管理中心</span></Space>} width={1120} footer={null} onCancel={onClose} className="version-center" destroyOnHidden>
      <div className="version-summary">
        <div><span>当前工作版本</span><strong>V{currentVersion}</strong></div>
        <div><span>已保存历史版本</span><strong>{versions.length}<small> 个</small></strong></div>
        <div><span>最新保存时间</span><strong className="date">{versions[0] ? new Date(versions[0].createdAt).toLocaleString('zh-CN', { hour12: false }) : '—'}</strong></div>
      </div>
      <Alert type="info" showIcon message="版本会同时保存页面配置和全部演示数据" description="浏览器会保留历史版本；建议定期点击“导出全部版本”，保存到本地文件，避免清理浏览器数据后丢失。" />
      <section className="version-save-panel">
        <h3><SaveOutlined /> 保存当前调整为新版本</h3>
        <Form form={form} layout="vertical" onFinish={(values) => { if (onSave(values)) form.setFieldsValue({ version: nextVersion(values.version), name: '调整版本', description: '' }); }}>
          <div className="version-form-grid">
            <Form.Item name="version" label="版本号" rules={[{ required: true, message: '请输入版本号' }, { pattern: /^[A-Za-z0-9._-]+$/, message: '仅使用字母、数字、点、横线或下划线' }]}><Input prefix="V" placeholder="2.0.1" /></Form.Item>
            <Form.Item name="name" label="版本名称" rules={[{ required: true, message: '请输入版本名称' }]}><Input placeholder="例如：客户字段调整版" /></Form.Item>
            <Form.Item name="description" label="修改说明"><Input placeholder="简要说明本次增加、删除或调整的内容" /></Form.Item>
            <Form.Item label=" "><Button block type="primary" htmlType="submit" icon={<SaveOutlined />}>保存新版本</Button></Form.Item>
          </div>
        </Form>
      </section>
      <div className="version-list-head">
        <div><h3>历史版本</h3><span>基线版本不可删除，其他版本可恢复、导出或删除</span></div>
        <Space>
          <input ref={fileRef} hidden type="file" accept=".json,application/json" onChange={(event) => importVersions(event.target.files?.[0])} />
          <Button icon={<ImportOutlined />} onClick={() => fileRef.current?.click()}>导入版本文件</Button>
          <Button icon={<CloudDownloadOutlined />} onClick={() => exportVersionArchive(systemName, versions)}>导出全部版本</Button>
        </Space>
      </div>
      <Table<VersionSnapshot> rowKey="id" size="small" columns={columns} dataSource={versions} pagination={{ pageSize: 6, showSizeChanger: false }} scroll={{ x: 980 }} />
    </Modal>
  );
}
