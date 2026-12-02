import * as React from 'react';
import { DetailsList, DetailsListLayoutMode, IColumn, SelectionMode, PrimaryButton, DefaultButton, SearchBox,
  TextField, Dropdown, IDropdownOption, Toggle, Dialog, DialogType, DialogFooter, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import { ReminderLogService } from '../../services/ReminderLogService';
import styles from './ReminderLog.module.scss';

interface IField { name: string; label: string; type: string; required?: boolean; choices?: string[]; }
const fields: IField[] = [
  { name: 'Title', label: 'Reminder Unique Key', type: 'text', required: true },
  { name: 'EntityType', label: 'Entity Type', type: 'choice', required: true, choices: ['Licence', 'Warranty'] },
  { name: 'EntityID', label: 'Entity ID', type: 'number', required: true },
  { name: 'ExpiryDate', label: 'Expiry Date', type: 'date', required: true },
  { name: 'ThresholdDays', label: 'Threshold Days', type: 'number', required: true },
  { name: 'SentOn', label: 'Sent On', type: 'date', required: false },
  { name: 'SendStatus', label: 'Send Status', type: 'choice', required: false, choices: ['Pending', 'Sent', 'Failed'] },
  { name: 'ErrorMessage', label: 'Error Message', type: 'multiline', required: false }
];
const emptyValues = (): any => { const v: any = {}; fields.forEach((f: IField) => { v[f.name] = f.type === 'boolean' ? false : ''; }); return v; };
const dateValue = (value: any): string => { if (!value) return ''; const d = new Date(value); return isNaN(d.getTime()) ? '' : d.toISOString().substring(0,10); };

export const ReminderLog: React.FC = () => {
  const [items, setItems] = React.useState<any[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [saving, setSaving] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string>('');
  const [search, setSearch] = React.useState<string>('');
  const [dialogOpen, setDialogOpen] = React.useState<boolean>(false);
  const [editingId, setEditingId] = React.useState<number | undefined>(undefined);
  const [values, setValues] = React.useState<any>(emptyValues());

  const loadItems = async (): Promise<void> => {
    setLoading(true); setError('');
    try { setItems(await ReminderLogService.getAll()); }
    catch (e) { setError(e && e.message ? e.message : 'Unable to load Reminder Log. Check the SharePoint list and permissions.'); }
    finally { setLoading(false); }
  };
  React.useEffect(() => { loadItems(); }, []);
  const openNew = (): void => { setEditingId(undefined); setValues(emptyValues()); setError(''); setDialogOpen(true); };
  const openEdit = (item: any): void => {
    const next: any = emptyValues();
    fields.forEach((f: IField) => {
      let val: any = item[f.name];
      if (f.type === 'date') val = dateValue(val);
      else if (f.type === 'boolean') val = !!val;
      else if (val === null || val === undefined) val = '';
      next[f.name] = val;
    });
    // Person columns are edited by email fields, not raw SharePoint lookup IDs.
    if (item.AssignedTo && next.AssignedToEmail === undefined) next.AssignedToEmail = item.AssignedTo.EMail || '';
    if (item.TargetPerson && next.TargetPersonEmail === undefined) next.TargetPersonEmail = item.TargetPerson.EMail || '';
    setEditingId(item.Id); setValues(next); setError(''); setDialogOpen(true);
  };
  const save = async (): Promise<void> => {
    for (let i=0; i<fields.length; i++) { const f: IField = fields[i];
      if (f.required && (values[f.name] === undefined || values[f.name] === null || String(values[f.name]).trim() === '')) { setError(f.label + ' is required.'); return; }
    }
    setSaving(true); setError('');
    try {
      if (editingId) await ReminderLogService.update(editingId, values); else await ReminderLogService.create(values);
      setDialogOpen(false); await loadItems();
    } catch (e) { setError(e && e.message ? e.message : 'Unable to save Reminder Log.'); }
    finally { setSaving(false); }
  };
  const renderField = (f: IField): JSX.Element => {
    const value: any = values[f.name];
    if (f.type === 'choice') { const options: IDropdownOption[] = (f.choices || []).map((c: string) => ({ key: c, text: c }));
      return <Dropdown label={f.label} required={!!f.required} selectedKey={value || undefined} options={options}
        onChange={(ev, option) => setValues({...values, [f.name]: option ? option.key : ''})} />; }
    if (f.type === 'boolean') return <Toggle label={f.label} checked={!!value} onText="Yes" offText="No"
      onChange={(ev, checked) => setValues({...values, [f.name]: !!checked})} />;
    return <TextField label={f.label} required={!!f.required} multiline={f.type === 'multiline'} rows={f.type === 'multiline' ? 3 : undefined}
      type={f.type === 'date' ? 'date' : f.type === 'number' ? 'number' : 'text'} value={value === undefined || value === null ? '' : String(value)}
      onChange={(ev, next) => setValues({...values, [f.name]: next || ''})} />;
  };
  const columns: IColumn[] = [
    { key: 'id', name: 'ID', fieldName: 'Id', minWidth: 45, maxWidth: 55 },
    ...fields.filter((f: IField) => f.type !== 'multiline').slice(0, 5).map((f: IField) => ({ key: f.name, name: f.label, fieldName: f.name, minWidth: 110, maxWidth: 220, isResizable: true })),
    ...(false ? [] : [{ key: 'actions', name: 'Actions', minWidth: 85, maxWidth: 95, onRender: (item: any) => <DefaultButton text="Edit" onClick={() => openEdit(item)} /> }])
  ];
  const filtered: any[] = items.filter((item: any) => !search || fields.some((f: IField) => String(item[f.name] === undefined || item[f.name] === null ? '' : item[f.name]).toLowerCase().indexOf(search.toLowerCase()) >= 0));
  return <div className={styles.screen}>
    <div className={styles.header}><div><h2>Reminder Log</h2><p>Track reminder deduplication keys, expiry dates and delivery results.</p><span>SharePoint list · {items.length} records</span></div>
      {!false && <PrimaryButton text="Add New" iconProps={{iconName:'Add'}} onClick={openNew} />}
    </div>
    {error && <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')}>{error}</MessageBar>}
    <SearchBox className={styles.search} placeholder="Search Reminder Log..." value={search} onChange={(ev,v) => setSearch(v || '')} />
    {loading ? <Spinner size={SpinnerSize.large} label="Loading records..." /> : <DetailsList items={filtered} columns={columns}
      setKey="ReminderLog" layoutMode={DetailsListLayoutMode.justified} selectionMode={SelectionMode.none} />}
    {!false && <Dialog hidden={!dialogOpen} onDismiss={() => !saving && setDialogOpen(false)}
      dialogContentProps={{ type: DialogType.largeHeader, title: (editingId ? 'Edit ' : 'Add ') + 'Reminder Log' }}
      modalProps={{
        isBlocking: saving,
        // styles:{main:{width:'min(1050px, calc(100vw - 48px))', maxWidth:1050}}
      }}
      minWidth={800}
    >
      <div className={styles.formGrid}>{fields.map((f: IField) => <div key={f.name} className={f.type === 'multiline' ? styles.fullWidth : ''}>{renderField(f)}</div>)}</div>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <DialogFooter><PrimaryButton text={saving ? 'Saving...' : 'Save'} onClick={save} disabled={saving} />
        <DefaultButton text="Cancel" onClick={() => setDialogOpen(false)} disabled={saving} /></DialogFooter>
    </Dialog>}
  </div>;
};

export const ReminderLogScreen: React.FC = () => <ReminderLog />;
