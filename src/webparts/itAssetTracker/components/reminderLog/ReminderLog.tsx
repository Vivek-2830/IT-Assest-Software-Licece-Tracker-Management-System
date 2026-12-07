import * as React from 'react';
import { DetailsList, DetailsListLayoutMode, IColumn, SelectionMode, SearchBox,
  TextField, Dropdown, IDropdownOption, Toggle, Dialog, DialogType, DialogFooter,
  DefaultButton, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import { ReminderLogService } from '../../services/ReminderLogService';
import styles from './ReminderLog.module.scss';

interface IField { name: string; label: string; type: string; required?: boolean; choices?: string[]; }
const fields: IField[] = [
  { name: 'Title', label: 'Title (Unique Key)', type: 'text', required: true },
  { name: 'EntityType', label: 'Entity Type', type: 'choice', required: true, choices: ['Licence', 'Warranty'] },
  { name: 'EntityID', label: 'Entity ID', type: 'number', required: true },
  { name: 'ExpiryDate', label: 'Expiry Date', type: 'date', required: true },
  { name: 'ThresholdDays', label: 'Threshold Days', type: 'number', required: true },
  { name: 'SentOn', label: 'Sent On', type: 'date', required: false },
  { name: 'SendStatus', label: 'Send Status', type: 'choice', required: false, choices: ['Pending', 'Sent', 'Failed'] },
  { name: 'ErrorMessage', label: 'Error Message', type: 'multiline', required: false }
];
const emptyValues = (): any => { const v: any = {}; fields.forEach((f: IField) => { v[f.name] = ''; }); return v; };
const dateValue = (value: any): string => { if (!value) return ''; const d = new Date(value); return isNaN(d.getTime()) ? '' : d.toISOString().substring(0,10); };

export const ReminderLog: React.FC = () => {
  const [items, setItems] = React.useState<any[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string>('');
  const [search, setSearch] = React.useState<string>('');
  const [viewOpen, setViewOpen] = React.useState<boolean>(false);
  const [viewValues, setViewValues] = React.useState<any>(emptyValues());

  const loadItems = async (): Promise<void> => {
    setLoading(true); setError('');
    try { setItems(await ReminderLogService.getAll()); }
    catch (e) { setError(e && e.message ? e.message : 'Unable to load Reminder Log. Check the SharePoint list and permissions.'); }
    finally { setLoading(false); }
  };
  React.useEffect(() => { loadItems(); }, []);

  const openView = (item: any): void => {
    const next: any = emptyValues();
    fields.forEach((f: IField) => {
      let val: any = item[f.name];
      if (f.type === 'date') val = dateValue(val);
      else if (val === null || val === undefined) val = '';
      next[f.name] = val;
    });
    setViewValues(next);
    setViewOpen(true);
  };

  const renderViewField = (f: IField): JSX.Element => {
    const value: any = viewValues[f.name];
    if (f.type === 'choice') {
      const options: IDropdownOption[] = (f.choices || []).map((c: string) => ({ key: c, text: c }));
      return <Dropdown label={f.label} selectedKey={value || undefined} options={options} disabled />;
    }
    if (f.type === 'boolean') {
      return <Toggle label={f.label} checked={!!value} disabled onText="Yes" offText="No" />;
    }
    return <TextField label={f.label} multiline={f.type === 'multiline'} rows={f.type === 'multiline' ? 3 : undefined}
      type={f.type === 'date' ? 'date' : f.type === 'number' ? 'number' : 'text'}
      value={value === undefined || value === null ? '' : String(value)} readOnly />;
  };

  const columns: IColumn[] = [
    { key: 'id', name: 'ID', fieldName: 'Id', minWidth: 45, maxWidth: 55 },
    ...fields.filter((f: IField) => f.type !== 'multiline').map((f: IField) => ({
      key: f.name, name: f.label, fieldName: f.name, minWidth: 110, maxWidth: 220, isResizable: true
    })),
    { key: 'actions', name: 'Actions', minWidth: 85, maxWidth: 95,
      onRender: (item: any) => <DefaultButton text="View" iconProps={{ iconName: 'View' }} onClick={() => openView(item)} /> }
  ];

  const filtered: any[] = items.filter((item: any) =>
    !search || fields.some((f: IField) => String(item[f.name] === undefined || item[f.name] === null ? '' : item[f.name]).toLowerCase().indexOf(search.toLowerCase()) >= 0)
  );

  return <div className={styles.screen}>
    <div className={styles.header}>
      <div><h2>Reminder Log</h2><p>View licence expiry reminders and delivery results.</p><span>SharePoint list · {items.length} records</span></div>
    </div>
    {error && <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')}>{error}</MessageBar>}
    <SearchBox className={styles.search} placeholder="Search Reminder Log..." value={search} onChange={(ev,v) => setSearch(v || '')} />
    {loading ? <Spinner size={SpinnerSize.large} label="Loading records..." /> :
      <DetailsList items={filtered} columns={columns} setKey="ReminderLog"
        layoutMode={DetailsListLayoutMode.justified} selectionMode={SelectionMode.none} />}
    <Dialog hidden={!viewOpen} onDismiss={() => setViewOpen(false)}
      dialogContentProps={{ type: DialogType.largeHeader, title: 'View Reminder Log' }}
      minWidth={800}>
      <div className={styles.formGrid}>
        {fields.map((f: IField) => <div key={f.name} className={f.type === 'multiline' ? styles.fullWidth : ''}>{renderViewField(f)}</div>)}
      </div>
      <DialogFooter><DefaultButton text="Close" onClick={() => setViewOpen(false)} /></DialogFooter>
    </Dialog>
  </div>;
};

export const ReminderLogScreen: React.FC = () => <ReminderLog />;
