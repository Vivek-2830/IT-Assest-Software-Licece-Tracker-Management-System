import * as React from 'react';
import {
  DetailsList, DetailsListLayoutMode, IColumn, SelectionMode, PrimaryButton, DefaultButton, SearchBox,
  TextField, Dropdown, IDropdownOption, Toggle, Dialog, DialogType, DialogFooter, MessageBar,
  MessageBarType, Spinner, SpinnerSize, IconButton
} from '@fluentui/react';
import { SoftwareLicenceService } from '../../services/SoftwareLicenceService';
import { ReminderLogService } from '../../services/ReminderLogService';
import { IReminderLog } from '../../models/IReminderLog';
import styles from './SoftwareLicences.module.scss';
import { StatusBadge } from '../shared/Shared';

interface IField { name: string; label: string; type: string; required?: boolean; choices?: string[]; readOnly?: boolean; }
const fields: IField[] = [
  { name: 'Title', label: 'Software Name', type: 'text', required: true },
  { name: 'LicenceCode', label: 'Licence Code', type: 'text', required: true },
  { name: 'Vendor', label: 'Vendor', type: 'text', required: true },
  { name: 'LicenceModel', label: 'Licence Model', type: 'choice', required: false, choices: ['Named-user seat', 'Device seat', 'Concurrent seat', 'Site/Unlimited', 'Non-seat', 'Perpetual'] },
  { name: 'PurchasedSeats', label: 'Purchased Seats', type: 'number', required: false },
  { name: 'AvailableSeats', label: 'Available Seats', type: 'number', required: false, readOnly: true },
  { name: 'StartDate', label: 'Start Date', type: 'date', required: false },
  { name: 'RenewalDate', label: 'Renewal Date', type: 'date', required: false },
  { name: 'Renewable', label: 'Renewable', type: 'boolean', required: false },
  { name: 'AutoRenew', label: 'Auto Renew', type: 'boolean', required: false },
  { name: 'BillingFrequency', label: 'Billing Frequency', type: 'choice', required: false, choices: ['Monthly', 'Quarterly', 'Yearly', 'One-time', 'Other'] },
  { name: 'Amount', label: 'Amount', type: 'number', required: false },
  { name: 'CurrencyCode', label: 'Currency', type: 'choice', required: false, choices: ['GBP', 'USD', 'INR', 'EUR'] },
  { name: 'LicenceStatus', label: 'Licence Status', type: 'choice', required: false, choices: ['Active', 'Cancelled', 'Expired', 'Archived'] },
  { name: 'VendorContact', label: 'Vendor Contact', type: 'text', required: false },
  { name: 'ContractReference', label: 'Contract Reference', type: 'text', required: false },
  { name: 'Notes', label: 'Notes', type: 'multiline', required: false }
];
const emptyValues = (): any => {
  const v: any = {};
  fields.forEach((f: IField) => { v[f.name] = f.type === 'boolean' ? false : ''; });
  return v;
};
const ukTodayKey = (): string => {
  const parts: string[] = new Intl.DateTimeFormat('en-GB', {
    timeZone: 'Europe/London', year: 'numeric', month: '2-digit', day: '2-digit'
  }).format(new Date()).split('/');
  return parts.length === 3 ? parts[2] + '-' + parts[1] + '-' + parts[0] : '';
};
const dateKey = (value: any): string => {
  if (!value) { return ''; }
  const d = new Date(value);
  return isNaN(d.getTime()) ? '' : d.getUTCFullYear() + '-' +
    ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
};
const daysUntil = (value: any): number | undefined => {
  const target = dateKey(value);
  const today = ukTodayKey();
  if (!target || !today) { return undefined; }
  return Math.round((Date.parse(target + 'T00:00:00Z') - Date.parse(today + 'T00:00:00Z')) / 86400000);
};
const dateValue = (value: any): string => {
  if (!value) { return ''; }
  const d = new Date(value);
  return isNaN(d.getTime()) ? '' : d.toISOString().substring(0, 10);
};

export const SoftwareLicences: React.FC = () => {
  const [items, setItems] = React.useState<any[]>([]);
  const [reminderLogs, setReminderLogs] = React.useState<IReminderLog[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [saving, setSaving] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string>('');
  const [search, setSearch] = React.useState<string>('');
  const [dialogOpen, setDialogOpen] = React.useState<boolean>(false);
  const [editingId, setEditingId] = React.useState<number | undefined>(undefined);
  const [viewMode, setViewMode] = React.useState<boolean>(false);
  const [deleteTarget, setDeleteTarget] = React.useState<any>(undefined);
  const [values, setValues] = React.useState<any>(emptyValues());

  const loadItems = async (): Promise<void> => {
    setLoading(true);
    setError('');
    try {
      const results: any[] = await Promise.all([
        SoftwareLicenceService.getAll(),
        ReminderLogService.getAll()
      ]);
      setItems(results[0]);
      setReminderLogs(results[1].filter((r: IReminderLog) => r.EntityType === 'Licence'));
    }
    catch (e) { setError(e && e.message ? e.message : 'Unable to load Software Licences. Check the SharePoint list and permissions.'); }
    finally { setLoading(false); }
  };
  React.useEffect(() => { loadItems(); }, []);

  const openNew = (): void => {
    setEditingId(undefined); setViewMode(false); setValues(emptyValues()); setError(''); setDialogOpen(true);
  };
  const openRecord = (item: any, readOnly: boolean): void => {
    const next: any = emptyValues();
    fields.forEach((f: IField) => {
      let val: any = item[f.name];
      if (f.type === 'date') { val = dateValue(val); }
      else if (f.type === 'boolean') { val = !!val; }
      else if (val === null || val === undefined) { val = ''; }
      next[f.name] = val;
    });
    setEditingId(item.Id);
    setViewMode(readOnly);
    setValues(next);
    setError('');
    setDialogOpen(true);
  };

  const save = async (): Promise<void> => {
    for (let i = 0; i < fields.length; i++) {
      const f: IField = fields[i];
      if (f.required && (values[f.name] === undefined || values[f.name] === null || String(values[f.name]).trim() === '')) {
        setError(f.label + ' is required.'); return;
      }
    }
    setSaving(true); setError('');
    try {
      if (editingId) { await SoftwareLicenceService.update(editingId, values); }
      else { await SoftwareLicenceService.create(values); }
      setDialogOpen(false);
      await loadItems();
    } catch (e) { setError(e && e.message ? e.message : 'Unable to save Software Licences.'); }
    finally { setSaving(false); }
  };

  const confirmDelete = async (): Promise<void> => {
    if (!deleteTarget) { return; }
    setSaving(true); setError('');
    try {
      await SoftwareLicenceService.delete(Number(deleteTarget.Id));
      setDeleteTarget(undefined);
      await loadItems();
    } catch (e) {
      setError(e && e.message ? e.message : 'Unable to delete Software Licence.');
      setDeleteTarget(undefined);
    } finally { setSaving(false); }
  };

  const renderField = (f: IField): JSX.Element => {
    const value: any = values[f.name];
    const disabled: boolean = viewMode || !!f.readOnly;
    if (f.type === 'choice') {
      const options: IDropdownOption[] = (f.choices || []).map((c: string) => ({ key: c, text: c }));
      return <Dropdown label={f.label} required={!!f.required} selectedKey={value || undefined} options={options}
        disabled={disabled} onChange={(ev, option) => setValues({...values, [f.name]: option ? option.key : ''})} />;
    }
    if (f.type === 'boolean') {
      return <Toggle label={f.label} checked={!!value} disabled={disabled} onText="Yes" offText="No"
        onChange={(ev, checked) => setValues({...values, [f.name]: !!checked})} />;
    }
    return <TextField label={f.label} required={!!f.required} disabled={disabled}
      multiline={f.type === 'multiline'} rows={f.type === 'multiline' ? 3 : undefined}
      type={f.type === 'date' ? 'date' : f.type === 'number' ? 'number' : 'text'}
      value={value === undefined || value === null ? '' : String(value)}
      onChange={(ev, next) => setValues({...values, [f.name]: next || ''})} />;
  };

  const reminderSummary = (item: any): string => {
    if (!item.RenewalDate) { return 'No renewal date'; }
    const licenceLogs: IReminderLog[] = reminderLogs.filter((r: IReminderLog) =>
      Number(r.EntityID) === Number(item.Id) && dateKey(r.ExpiryDate) === dateKey(item.RenewalDate));
    const sent15: boolean = licenceLogs.some((r: IReminderLog) => Number(r.ThresholdDays) === 15 && r.SendStatus === 'Sent');
    const sent7: boolean = licenceLogs.some((r: IReminderLog) => Number(r.ThresholdDays) === 7 && r.SendStatus === 'Sent');
    const failed15: boolean = licenceLogs.some((r: IReminderLog) => Number(r.ThresholdDays) === 15 && r.SendStatus === 'Failed');
    const failed7: boolean = licenceLogs.some((r: IReminderLog) => Number(r.ThresholdDays) === 7 && r.SendStatus === 'Failed');
    const pending15: boolean = licenceLogs.some((r: IReminderLog) => Number(r.ThresholdDays) === 15 && r.SendStatus === 'Pending');
    const pending7: boolean = licenceLogs.some((r: IReminderLog) => Number(r.ThresholdDays) === 7 && r.SendStatus === 'Pending');
    const remaining: number | undefined = daysUntil(item.RenewalDate);
    const labels: string[] = [];
    if (remaining === 15) { labels.push(sent15 ? '15-day sent' : failed15 ? '15-day failed' : pending15 ? '15-day pending' : '15-day due'); }
    if (remaining === 7) { labels.push(sent7 ? '7-day sent' : failed7 ? '7-day failed' : pending7 ? '7-day pending' : '7-day due'); }
    if (sent15 && remaining !== 15) { labels.push('15-day sent'); }
    if (pending15 && remaining !== 15) { labels.push('15-day pending'); }
    if (sent7 && remaining !== 7) { labels.push('7-day sent'); }
    if (pending7 && remaining !== 7) { labels.push('7-day pending'); }
    if (failed15 && !sent15 && remaining !== 15) { labels.push('15-day failed'); }
    if (failed7 && !sent7 && remaining !== 7) { labels.push('7-day failed'); }
    if (remaining !== undefined && remaining < 0) { return 'Renewal date passed'; }
    return labels.length ? labels.join(' · ') : 'No reminder due';
  };

  const columns: IColumn[] = [
    { key: 'id', name: 'ID', fieldName: 'Id', minWidth: 45, maxWidth: 55 },
    { key: 'title', name: 'Software Name', fieldName: 'Title', minWidth: 140, maxWidth: 220, isResizable: true },
    { key: 'code', name: 'Licence Code', fieldName: 'LicenceCode', minWidth: 110, maxWidth: 160 },
    { key: 'vendor', name: 'Vendor', fieldName: 'Vendor', minWidth: 100, maxWidth: 150 },
    { key: 'purchased', name: 'Purchased Seats', fieldName: 'PurchasedSeats', minWidth: 95, maxWidth: 120 },
    { key: 'available', name: 'Available Seats', fieldName: 'AvailableSeats', minWidth: 95, maxWidth: 120 },
    { key: 'renewal', name: 'Renewal Date', fieldName: 'RenewalDate', minWidth: 105, maxWidth: 125,
      onRender: (item: any) => item.RenewalDate ? dateValue(item.RenewalDate) : '—' },
    // { key: 'reminder', name: 'Renewal Reminder', minWidth: 150, maxWidth: 190,
    //   onRender: (item: any) => <span>{reminderSummary(item)}</span> },
    { key: 'status', name: 'Status', fieldName: 'LicenceStatus', minWidth: 90, maxWidth: 110,
      onRender: (item: any) => <StatusBadge value={item.LicenceStatus} /> },
    { key: 'actions', name: 'Actions', minWidth: 105, maxWidth: 115, onRender: (item: any) => <div style={{display:'flex', alignItems:'center', gap:4}}>
      <IconButton iconProps={{iconName:'View'}} title="View" ariaLabel="View Software Licence" onClick={() => openRecord(item, true)} />
      <IconButton iconProps={{iconName:'Edit'}} title="Edit" ariaLabel="Edit Software Licence" onClick={() => openRecord(item, false)} />
      <IconButton iconProps={{iconName:'Delete'}} title="Delete" ariaLabel="Delete Software Licence" onClick={() => setDeleteTarget(item)} />
    </div> }
  ];
  const filtered: any[] = items.filter((item: any) => !search || fields.some((f: IField) =>
    String(item[f.name] === undefined || item[f.name] === null ? '' : item[f.name]).toLowerCase().indexOf(search.toLowerCase()) >= 0));

  return <div className={styles.screen}>
    <div className={styles.header}>
      <div><h2>Software Licences</h2><p>Manage software products, vendors, licence seats, renewals and costs.</p>
        <span>SharePoint list · {items.length} records</span></div>
      <PrimaryButton text="Add New" iconProps={{iconName:'Add'}} onClick={openNew} />
    </div>
    {error && <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')}>{error}</MessageBar>}
    <SearchBox className={styles.search} placeholder="Search Software Licences..." value={search} onChange={(ev, v) => setSearch(v || '')} />
    {loading ? <Spinner size={SpinnerSize.large} label="Loading records..." /> :
      <DetailsList items={filtered} columns={columns} setKey="SoftwareLicences"
        layoutMode={DetailsListLayoutMode.justified} selectionMode={SelectionMode.none} />}
    {!loading && filtered.length === 0 && <div className={styles.empty}>No records found. Add a new record or adjust your search.</div>}

    <Dialog hidden={!dialogOpen} onDismiss={() => !saving && setDialogOpen(false)}
      dialogContentProps={{ type: DialogType.largeHeader, title: viewMode ? 'View Software Licence' : (editingId ? 'Edit Software Licence' : 'Add Software Licence') }}
      modalProps={{ isBlocking: saving, styles: { main: { width: 'min(1050px, calc(100vw - 48px))', maxWidth: 1050 } } }}
      minWidth={800}>
      <div className={styles.formGrid}>
        {fields.map((f: IField) => <div key={f.name} className={f.type === 'multiline' ? styles.fullWidth : ''}>{renderField(f)}</div>)}
      </div>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <DialogFooter>
        {!viewMode && <PrimaryButton text={saving ? 'Saving...' : 'Save'} onClick={save} disabled={saving} />}
        <DefaultButton text="Close" onClick={() => setDialogOpen(false)} disabled={saving} />
      </DialogFooter>
    </Dialog>

    <Dialog hidden={!deleteTarget} onDismiss={() => !saving && setDeleteTarget(undefined)}
      dialogContentProps={{ type: DialogType.normal, title: 'Delete Software Licence',
        subText: deleteTarget ? 'Are you sure you want to delete "' + deleteTarget.Title + '"? This action cannot be undone.' : '' }}
      modalProps={{ isBlocking: saving }}>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <DialogFooter>
        <PrimaryButton text={saving ? 'Deleting...' : 'Delete'} onClick={confirmDelete} disabled={saving} />
        <DefaultButton text="Cancel" onClick={() => setDeleteTarget(undefined)} disabled={saving} />
      </DialogFooter>
    </Dialog>
  </div>;
};

export const SoftwareLicencesScreen: React.FC = () => <SoftwareLicences />;
