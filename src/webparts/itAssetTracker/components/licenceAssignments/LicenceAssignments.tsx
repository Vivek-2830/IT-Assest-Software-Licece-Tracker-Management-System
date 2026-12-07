import * as React from 'react';
import {
  DetailsList, DetailsListLayoutMode, IColumn, SelectionMode, PrimaryButton, DefaultButton, SearchBox,
  TextField, Dropdown, IDropdownOption, Dialog, DialogType, DialogFooter, MessageBar, MessageBarType,
  Spinner, SpinnerSize, NormalPeoplePicker, IPersonaProps, IconButton
} from '@fluentui/react';
import { sp } from '@pnp/sp';
import { LicenceAssignmentService } from '../../services/LicenceAssignmentService';
import { ILicenceLookupOption } from '../../models/ILicenceAssignment';
import styles from './LicenceAssignments.module.scss';
import { StatusBadge, PersonCell } from '../shared/Shared';

interface IFormValues {
  Title: string; LicenceID: number | ''; TargetPersonEmail: string; TargetAssetID: string; LicenceCodeSnapshot: string;
  AssignedDate: string; ReclaimedDate: string; AllocationStatus: string; Notes: string;
}
const emptyValues = (): IFormValues => ({ Title: '', LicenceID: '', TargetPersonEmail: '', TargetAssetID: '', LicenceCodeSnapshot: '', AssignedDate: '', ReclaimedDate: '', AllocationStatus: 'Open', Notes: '' });
const dateValue = (value: any): string => { if (!value) { return ''; } const d = new Date(value); return isNaN(d.getTime()) ? '' : d.toISOString().substring(0, 10); };

export const LicenceAssignments: React.FC = () => {
  const [items, setItems] = React.useState<any[]>([]);
  const [licences, setLicences] = React.useState<ILicenceLookupOption[]>([]);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [saving, setSaving] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string>('');
  const [search, setSearch] = React.useState<string>('');
  const [dialogOpen, setDialogOpen] = React.useState<boolean>(false);
  const [editingId, setEditingId] = React.useState<number | undefined>(undefined);
  const [values, setValues] = React.useState<IFormValues>(emptyValues());
  const [targetPerson, setTargetPerson] = React.useState<IPersonaProps[]>([]);
  const [deleteItem, setDeleteItem] = React.useState<any | undefined>(undefined);
  const [viewItem, setViewItem] = React.useState<any | undefined>(undefined);

  const loadItems = async (): Promise<void> => {
    setLoading(true); setError('');
    try {
      const result = await Promise.all([LicenceAssignmentService.getAll(), LicenceAssignmentService.getLicenceOptions()]);
      setItems(result[0]); setLicences(result[1]);
    } catch (e) { setError(e && e.message ? e.message : 'Unable to load Licence Assignments or Software Licences.'); }
    finally { setLoading(false); }
  };
  React.useEffect(() => { loadItems(); }, []);

  const resolvePeopleSuggestions = async (filterText: string): Promise<IPersonaProps[]> => {
    const searchText: string = (filterText || '').trim().replace(/'/g, "''");
    if (searchText.length < 2) { return []; }
    const users: any[] = await sp.web.siteUsers
      .filter("substringof('" + searchText + "',Title) or substringof('" + searchText + "',Email)")
      .top(50).get();
    return users.map((user: any) => ({
      text: user.Title,
      secondaryText: user.Email || user.EMail || '',
      id: String(user.Id)
    }));
  };

  const openNew = (): void => {
    setEditingId(undefined); setValues(emptyValues()); setTargetPerson([]); setError(''); setDialogOpen(true);
  };
  const openView = (item: any): void => { setViewItem(item); };

  const openEdit = (item: any): void => {
    setValues({
      Title: item.Title || '',
      LicenceID: item.LicenceIDId || item.LicenceID || '',
      TargetPersonEmail: item.TargetPerson ? (item.TargetPerson.EMail || item.TargetPerson.Email || '') : '',
      TargetAssetID: item.TargetAssetID === null || item.TargetAssetID === undefined ? '' : String(item.TargetAssetID),
      LicenceCodeSnapshot: item.LicenceCodeSnapshot || '',
      AssignedDate: dateValue(item.AssignedDate),
      ReclaimedDate: dateValue(item.ReclaimedDate),
      AllocationStatus: item.AllocationStatus || 'Open',
      Notes: item.Notes || ''
    });
    setTargetPerson(item.TargetPerson ? [{
      text: item.TargetPerson.Title || item.TargetPerson.EMail,
      secondaryText: item.TargetPerson.EMail || item.TargetPerson.Email || '',
      id: item.TargetPerson.Id ? String(item.TargetPerson.Id) : undefined
    }] : []);
    setEditingId(item.Id); setError(''); setDialogOpen(true);
  };

  const save = async (): Promise<void> => {
    if (!values.LicenceID) { setError('Licence ID is required. Select a licence from the dropdown.'); return; }
    if (!values.AssignedDate) { setError('Assigned Date is required.'); return; }
    if (targetPerson.length > 0) {
      values.TargetPersonEmail = String(targetPerson[0].secondaryText || '');
    } else { values.TargetPersonEmail = ''; }
    setSaving(true); setError('');
    try {
      if (editingId) { await LicenceAssignmentService.update(editingId, values); }
      else { await LicenceAssignmentService.create(values); }
      setDialogOpen(false); await loadItems();
    } catch (e) { setError(e && e.message ? e.message : 'Unable to save Licence Assignment.'); }
    finally { setSaving(false); }
  };

  const confirmDelete = async (): Promise<void> => {
    if (!deleteItem) { return; }
    setSaving(true); setError('');
    try {
      await LicenceAssignmentService.delete(deleteItem.Id);
      setDeleteItem(undefined);
      await loadItems();
    } catch (e) {
      setError(e && e.message ? e.message : 'Unable to delete Licence Assignment.');
    } finally {
      setSaving(false);
    }
  };

  const licenceOptions: IDropdownOption[] = licences
    .filter((licence: ILicenceLookupOption) => String(licence.LicenceStatus).toLowerCase() === 'active')
    .map((licence: ILicenceLookupOption) => ({
    key: licence.Id,
    text: 'ID: ' + licence.Id + ' - ' + licence.Title + ' (' + licence.LicenceStatus + ')'
  }));
  const filtered: any[] = items.filter((item: any) => {
    if (!search) { return true; }
    const personName: string = item.TargetPerson ? (item.TargetPerson.Title || item.TargetPerson.EMail || '') : '';
    return [item.Title, item.LicenceIDId || item.LicenceID, item.TargetAssetID, item.LicenceCodeSnapshot, personName, item.AllocationStatus, item.Notes]
      .some((v: any) => String(v === null || v === undefined ? '' : v).toLowerCase().indexOf(search.toLowerCase()) >= 0);
  });
  const columns: IColumn[] = [
    { key: 'id', name: 'ID', fieldName: 'Id', minWidth: 45, maxWidth: 55 },
    { key: 'licence', name: 'Licence ID', minWidth: 100, maxWidth: 130, onRender: (item: any) => item.LicenceIDId || item.LicenceID || '' },
    { key: 'person', name: 'Target Person', minWidth: 150, maxWidth: 220, onRender: (item: any) => <PersonCell name={item.TargetPerson ? (item.TargetPerson.Title || item.TargetPerson.EMail) : ''} /> },
    { key: 'licenceCode', name: 'Licence Code Snapshot', fieldName: 'LicenceCodeSnapshot', minWidth: 160, maxWidth: 210 },
    { key: 'assigned', name: 'Assigned Date', minWidth: 100, maxWidth: 130, onRender: (item: any) => dateValue(item.AssignedDate) },
    { key: 'reclaimed', name: 'Reclaimed Date', minWidth: 100, maxWidth: 130, onRender: (item: any) => dateValue(item.ReclaimedDate) },
    { key: 'status', name: 'Status', minWidth: 90, maxWidth: 120, onRender: (item: any) => <StatusBadge value={item.AllocationStatus} /> },
    { key: 'actions', name: 'Actions', minWidth: 120, maxWidth: 150, onRender: (item: any) => {
      const isClosed: boolean = String(item.AllocationStatus || '').trim().toLowerCase() === 'closed';
      return <div>
        {!isClosed && <IconButton iconProps={{ iconName: 'Edit' }} title="Edit" ariaLabel="Edit Licence Assignment" onClick={() => openEdit(item)} />}
        <IconButton iconProps={{ iconName: 'View' }} title="View" ariaLabel="View Licence Assignment" onClick={() => openView(item)} />
        <IconButton iconProps={{ iconName: 'Delete' }} title="Delete" ariaLabel="Delete Licence Assignment" onClick={() => setDeleteItem(item)} />
      </div>;
    } }
  ];

  return <div className={styles.screen}>
    <div className={styles.header}><div><h2>Licence Assignments</h2><p>Allocate and reclaim named-user, device and concurrent licence seats.</p><span>SharePoint list · {items.length} records</span></div>
      <PrimaryButton text="Add New" iconProps={{ iconName: 'Add' }} onClick={openNew} />
    </div>
    {error && !dialogOpen && <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')}>{error}</MessageBar>}
    <SearchBox className={styles.search} placeholder="Search Licence Assignments..." value={search} onChange={(ev, v) => setSearch(v || '')} />
    {loading ? <Spinner size={SpinnerSize.large} label="Loading records..." /> : <DetailsList items={filtered} columns={columns}
      setKey="LicenceAssignments" layoutMode={DetailsListLayoutMode.justified} selectionMode={SelectionMode.none} />}
    {!loading && filtered.length === 0 && <div className="empty">No records found. Add a new record or adjust your search.</div>}
    <Dialog hidden={!dialogOpen} onDismiss={() => !saving && setDialogOpen(false)}
      dialogContentProps={{ type: DialogType.largeHeader, title: (editingId ? 'Edit ' : 'Add ') + 'Licence Assignment' }}
      modalProps={{
        isBlocking: saving,
        // styles: { main: { width: 'min(1050px, calc(100vw - 48px))', maxWidth: 1050 } } 
      }}
      minWidth={800}
    >
      <div className={styles.formGrid}>
        <div><TextField label="Allocation Title" value={values.Title} onChange={(ev, v) => setValues({ ...values, Title: v || '' })} /></div>
        <div><Dropdown label="Licence ID" placeholder="Select Software_Licences item ID" required options={licenceOptions}
          selectedKey={values.LicenceID ? Number(values.LicenceID) : undefined}
          onChange={(ev, option) => {
            const selectedLicence: ILicenceLookupOption | undefined = option
              ? licences.filter((licence: ILicenceLookupOption) => licence.Id === Number(option.key))[0]
              : undefined;
            setValues({ ...values, LicenceID: option ? Number(option.key) : '', LicenceCodeSnapshot: selectedLicence ? selectedLicence.LicenceCode : '' });
          }} /></div>
        <div><label className={styles.fieldLabel}>Target Person</label>
          <NormalPeoplePicker
            selectedItems={targetPerson}
            onResolveSuggestions={resolvePeopleSuggestions}
            onChange={(people) => {
              const selected: IPersonaProps[] = people || [];
              setTargetPerson(selected);
              setValues({ ...values, TargetPersonEmail: selected.length ? String(selected[0].secondaryText || '') : '' });
            }}
            itemLimit={1} resolveDelay={400} pickerSuggestionsProps={{ suggestionsHeaderText: 'Suggested people', noResultsFoundText: 'No people found' }}
            inputProps={{ placeholder: 'Search by employee name or email' }} />
        </div>
        <div><TextField label="Licence Code Snapshot" value={values.LicenceCodeSnapshot}
          readOnly disabled description="Automatically populated from the selected software licence." /></div>
        {/* <div><TextField label="Target Asset ID" type="number" value={values.TargetAssetID}
          onChange={(ev, v) => setValues({ ...values, TargetAssetID: v || '' })} /></div> */}
        <div><TextField label="Assigned Date" type="date" required value={values.AssignedDate}
          onChange={(ev, v) => setValues({ ...values, AssignedDate: v || '' })} /></div>
        <div><TextField label="Reclaimed Date" type="date" value={values.ReclaimedDate}
          onChange={(ev, v) => setValues({ ...values, ReclaimedDate: v || '', AllocationStatus: v ? 'Reclaimed' : values.AllocationStatus })} /></div>
        <div><Dropdown label="Allocation Status" selectedKey={values.AllocationStatus} options={[
          { key: 'Open', text: 'Open' }, { key: 'Closed', text: 'Closed' }
        ]} onChange={(ev, option) => setValues({ ...values, AllocationStatus: option ? String(option.key) : 'Open' })} /></div>
        <div className={styles.fullWidth}><TextField label="Notes" multiline rows={3} value={values.Notes}
          onChange={(ev, v) => setValues({ ...values, Notes: v || '' })} /></div>
      </div>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <DialogFooter>
        <PrimaryButton text={saving ? 'Saving...' : 'Save'} onClick={save} disabled={saving} />
        <DefaultButton text="Cancel" onClick={() => setDialogOpen(false)} disabled={saving} />
      </DialogFooter>
    </Dialog>
    <Dialog hidden={!viewItem} onDismiss={() => setViewItem(undefined)}
      dialogContentProps={{ type: DialogType.largeHeader, title: 'View Licence Assignment' }}
      modalProps={{ isBlocking: false }} minWidth={600}>
      {viewItem && <div className={styles.formGrid}>
        <div><TextField label="Allocation Title" value={viewItem.Title || ''} readOnly /></div>
        <div><TextField label="Licence ID" value={String(viewItem.LicenceIDId || viewItem.LicenceID || '')} readOnly /></div>
        <div><TextField label="Target Person" value={viewItem.TargetPerson ? (viewItem.TargetPerson.Title || viewItem.TargetPerson.EMail || '') : ''} readOnly /></div>
        <div><TextField label="Licence Code Snapshot" value={viewItem.LicenceCodeSnapshot || ''} readOnly /></div>
        {/* <div><TextField label="Target Asset ID" value={String(viewItem.TargetAssetID === null || viewItem.TargetAssetID === undefined ? '' : viewItem.TargetAssetID)} readOnly /></div> */}
        <div><TextField label="Assigned Date" value={dateValue(viewItem.AssignedDate)} readOnly /></div>
        <div><TextField label="Reclaimed Date" value={dateValue(viewItem.ReclaimedDate)} readOnly /></div>
        <div><TextField label="Allocation Status" value={viewItem.AllocationStatus || ''} readOnly /></div>
        <div className={styles.fullWidth}><TextField label="Notes" value={viewItem.Notes || ''} multiline rows={3} readOnly /></div>
      </div>}
      <DialogFooter><DefaultButton text="Close" onClick={() => setViewItem(undefined)} /></DialogFooter>
    </Dialog>
    <Dialog hidden={!deleteItem} onDismiss={() => !saving && setDeleteItem(undefined)}
      dialogContentProps={{ type: DialogType.normal, title: 'Delete Licence Assignment' }}
      modalProps={{ isBlocking: saving }}>
      <p>Are you sure you want to delete this licence assignment?</p>
      {deleteItem && <p><strong>{deleteItem.Title || ('Assignment #' + deleteItem.Id)}</strong></p>}
      <DialogFooter>
        <PrimaryButton text={saving ? 'Deleting...' : 'Delete'} onClick={confirmDelete} disabled={saving} />
        <DefaultButton text="Cancel" onClick={() => setDeleteItem(undefined)} disabled={saving} />
      </DialogFooter>
    </Dialog>
  </div>;
};

export const LicenceAssignmentsScreen: React.FC = () => <LicenceAssignments />;
