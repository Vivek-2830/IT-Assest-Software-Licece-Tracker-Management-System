import * as React from 'react';
import { sp } from '@pnp/sp';
import {
  DetailsList, DetailsListLayoutMode, IColumn, SelectionMode, PrimaryButton, DefaultButton, SearchBox,
  TextField, Dropdown, IDropdownOption, Dialog, DialogType, DialogFooter, MessageBar, MessageBarType,
  Spinner, SpinnerSize, NormalPeoplePicker, IPersonaProps, IconButton
} from '@fluentui/react';
import { AssetAssignmentService, IAssetLookupOption } from '../../services/AssetAssignmentService';
import styles from './AssetAssignments.module.scss';
import { StatusBadge, PersonCell } from '../shared/Shared';

interface IField {
  name: string;
  label: string;
  type: string;
  required?: boolean;
  choices?: string[];
}

const fields: IField[] = [
  { name: 'Title', label: 'Assignment Title', type: 'text' },
  { name: 'AssetID', label: 'Asset ID (Asset Tag)', type: 'lookup', required: true },
  { name: 'AssignedToEmail', label: 'Assigned To', type: 'person', required: true },
  { name: 'AssignedByEmail', label: 'Assigned By', type: 'person' },
  { name: 'AssignedDate', label: 'Assigned Date', type: 'date', required: true },
  { name: 'ReturnedDate', label: 'Returned Date', type: 'date' },
  { name: 'ConditionIn', label: 'Condition In', type: 'choice', choices: ['Good', 'Fair', 'Damaged'] },
  { name: 'ConditionOut', label: 'Condition Out', type: 'choice', choices: ['Good', 'Fair', 'Damaged'] },
  { name: 'AssignmentStatus', label: 'Assignment Status', type: 'choice', choices: ['Assigned', 'Closed'] },
  { name: 'ReceivedByEmail', label: 'Received By', type: 'person' },
  { name: 'Notes', label: 'Notes', type: 'multiline' }
];

const emptyValues = (): any => {
  const value: any = {};
  fields.forEach((field: IField) => { value[field.name] = ''; });
  value.AssignmentStatus = 'Assigned';
  return value;
};

const dateValue = (value: any): string => {
  if (!value) { return ''; }
  const date: Date = new Date(value);
  return isNaN(date.getTime()) ? '' : date.toISOString().substring(0, 10);
};

const toPersona = (person: any): IPersonaProps[] => {
  if (!person) { return []; }
  const email: string = person.EMail || person.Email || '';
  return [{
    text: person.Title || email,
    secondaryText: email
  }];
};

export const AssetAssignments: React.FC = () => {
  const [items, setItems] = React.useState<any[]>([]);
  const [assetOptions, setAssetOptions] = React.useState<IAssetLookupOption[]>([]);
  const [assetsLoading, setAssetsLoading] = React.useState<boolean>(false);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [saving, setSaving] = React.useState<boolean>(false);
  const [error, setError] = React.useState<string>('');
  const [search, setSearch] = React.useState<string>('');
  const [dialogOpen, setDialogOpen] = React.useState<boolean>(false);
  const [viewOnly, setViewOnly] = React.useState<boolean>(false);
  const [deleteTarget, setDeleteTarget] = React.useState<any>(undefined);
  const [editingId, setEditingId] = React.useState<number | undefined>(undefined);
  const [values, setValues] = React.useState<any>(emptyValues());

  const [assignedToPeople, setAssignedToPeople] = React.useState<IPersonaProps[]>([]);
  const [assignedByPeople, setAssignedByPeople] = React.useState<IPersonaProps[]>([]);
  const [receivedByPeople, setReceivedByPeople] = React.useState<IPersonaProps[]>([]);

  const loadItems = async (): Promise<void> => {
    setLoading(true);
    setError('');
    try {
      setItems(await AssetAssignmentService.getAll());
    } catch (e) {
      setError(e && e.message ? e.message : 'Unable to load Asset Assignments. Check the SharePoint list and permissions.');
    } finally {
      setLoading(false);
    }
  };

  const loadAssetOptions = async (): Promise<void> => {
    setAssetsLoading(true);
    try {
      setAssetOptions(await AssetAssignmentService.getAssetLookupOptions());
    } catch (e) {
      setError(e && e.message ? e.message : 'Unable to load assets for the Asset ID dropdown.');
    } finally {
      setAssetsLoading(false);
    }
  };

  React.useEffect(() => {
    loadItems();
    loadAssetOptions();
  }, []);

  const resolvePeopleSuggestions = async (filterText: string): Promise<IPersonaProps[]> => {
    const searchText: string = (filterText || '').trim().replace(/'/g, "''");
    if (searchText.length < 2) { return []; }

    const users: any[] = await sp.web.siteUsers
      .filter("substringof('" + searchText + "',Title) or substringof('" + searchText + "',Email)")
      .select('Id', 'Title', 'Email')
      .top(50)
      .get();

    return users.map((user: any) => ({
      text: user.Title || user.Email,
      secondaryText: user.Email || ''
    })) as IPersonaProps[];
  };

  const onPersonChange = (
    items: IPersonaProps[] | undefined,
    fieldName: string,
    setter: (people: IPersonaProps[]) => void
  ): void => {
    const selected: IPersonaProps[] = items || [];
    setter(selected.slice(0, 1));
    setValues((previous: any) => ({
      ...previous,
      [fieldName]: selected.length ? String(selected[0].secondaryText || '') : ''
    }));
  };

  const openNew = (): void => {
    setViewOnly(false);
    setEditingId(undefined);
    setValues(emptyValues());
    setAssignedToPeople([]);
    setAssignedByPeople([]);
    setReceivedByPeople([]);
    setError('');
    setDialogOpen(true);
  };

  const openEdit = (item: any): void => {
    setViewOnly(false);
    const next: any = emptyValues();
    fields.forEach((field: IField) => {
      let value: any = field.name === 'AssetID'
        ? (item.AssetIDId || item.AssetID || '')
        : item[field.name];

      if (field.type === 'date') { value = dateValue(value); }
      if (value === null || value === undefined) { value = ''; }
      next[field.name] = value;
    });

    next.AssignedToEmail = item.AssignedTo ? (item.AssignedTo.EMail || '') : '';
    next.AssignedByEmail = item.AssignedBy ? (item.AssignedBy.EMail || '') : '';
    next.ReceivedByEmail = item.ReceivedBy ? (item.ReceivedBy.EMail || '') : '';

    setAssignedToPeople(toPersona(item.AssignedTo));
    setAssignedByPeople(toPersona(item.AssignedBy));
    setReceivedByPeople(toPersona(item.ReceivedBy));
    setEditingId(item.Id);
    setValues(next);
    setError('');
    setDialogOpen(true);
  };

  const openView = (item: any): void => {
    openEdit(item);
    setViewOnly(true);
  };

  const confirmDelete = async (): Promise<void> => {
    if (!deleteTarget) { return; }
    setSaving(true);
    setError('');
    try {
      await AssetAssignmentService.delete(deleteTarget.Id);
      setDeleteTarget(undefined);
      await loadItems();
      await loadAssetOptions();
    } catch (e) {
      setError(e && e.message ? e.message : 'Unable to delete Asset Assignment.');
    } finally {
      setSaving(false);
    }
  };

  const save = async (): Promise<void> => {
    for (let i: number = 0; i < fields.length; i++) {
      const field: IField = fields[i];
      if (field.required && (values[field.name] === undefined ||
        values[field.name] === null || String(values[field.name]).trim() === '')) {
        setError(field.label + ' is required.');
        return;
      }
    }

    if (values.ReturnedDate && values.AssignedDate &&
      new Date(values.ReturnedDate) < new Date(values.AssignedDate)) {
      setError('Returned Date cannot be earlier than Assigned Date.');
      return;
    }

    setSaving(true);
    setError('');
    try {
      if (editingId) {
        await AssetAssignmentService.update(editingId, values);
      } else {
        await AssetAssignmentService.create(values);
      }
      setDialogOpen(false);
      await loadItems();
      // Refresh the asset dropdown so newly assigned assets show their latest status.
      await loadAssetOptions();
    } catch (e) {
      setError(e && e.message ? e.message : 'Unable to save Asset Assignments.');
    } finally {
      setSaving(false);
    }
  };

  const renderField = (field: IField): JSX.Element => {
    const value: any = values[field.name];

    if (field.type === 'person') {
      let selectedItems: IPersonaProps[] = [];
      let setter: (people: IPersonaProps[]) => void = setAssignedToPeople;

      if (field.name === 'AssignedToEmail') {
        selectedItems = assignedToPeople;
        setter = setAssignedToPeople;
      } else if (field.name === 'AssignedByEmail') {
        selectedItems = assignedByPeople;
        setter = setAssignedByPeople;
      } else {
        selectedItems = receivedByPeople;
        setter = setReceivedByPeople;
      }

      return <div className={styles.personField}>
        <label className={styles.personLabel}>{field.label}{field.required ? ' *' : ''}</label>
        <NormalPeoplePicker
          selectedItems={selectedItems}
          onResolveSuggestions={resolvePeopleSuggestions}
          disabled={viewOnly}
          onChange={(people) => onPersonChange(people, field.name, setter)}
          itemLimit={1}
          resolveDelay={400}
          pickerSuggestionsProps={{ suggestionsHeaderText: 'Suggested people', noResultsFoundText: 'No users found' }}
          inputProps={{ placeholder: 'Search SharePoint users...' }}
        />
      </div>;
    }

    if (field.type === 'lookup' && field.name === 'AssetID') {
      const options: IDropdownOption[] = assetOptions
        .filter((asset: IAssetLookupOption) => {
          const isCurrentSelection: boolean = !!editingId && Number(value) === asset.Id;
          const isAvailable: boolean = asset.AssetStatus === 'Available' && !asset.ArchivedOn;
          // Keep the current asset visible while editing an open assignment.
          return isAvailable || isCurrentSelection;
        })
        .map((asset: IAssetLookupOption) => ({
          key: asset.Id,
          text: asset.AssetTag + (asset.Title ? ' - ' + asset.Title : '') + ' (' + asset.AssetStatus + ')'
        }));

      return <Dropdown
        label={field.label}
        required={!!field.required}
        placeholder={assetsLoading ? 'Loading assets...' : 'Select an asset by Asset Tag'}
        options={options}
        selectedKey={value ? Number(value) : undefined}
        disabled={viewOnly || assetsLoading || options.length === 0}
        onChange={(ev, option) => setValues({ ...values, AssetID: option ? Number(option.key) : '' })}
        calloutProps={{ calloutMaxHeight: 320 }}
      />;
    }

    if (field.type === 'choice') {
      const options: IDropdownOption[] = (field.choices || []).map((choice: string) => ({
        key: choice,
        text: choice
      }));
      return <Dropdown
        label={field.label}
        required={!!field.required}
        selectedKey={value || undefined}
        disabled={viewOnly}
        options={options}
        onChange={(ev, option) => setValues({ ...values, [field.name]: option ? option.key : '' })}
      />;
    }

    return <TextField
      label={field.label}
      required={!!field.required}
      multiline={field.type === 'multiline'}
      rows={field.type === 'multiline' ? 3 : undefined}
      type={field.type === 'date' ? 'date' : field.type === 'number' ? 'number' : 'text'}
      value={value === undefined || value === null ? '' : String(value)}
      readOnly={viewOnly}
      onChange={(ev, next) => setValues({ ...values, [field.name]: next || '' })}
    />;
  };

  const columns: IColumn[] = [
    { key: 'id', name: 'ID', fieldName: 'Id', minWidth: 45, maxWidth: 55 },
    {
      key: 'assetTag', name: 'Asset Tag', fieldName: 'AssetTag',
      minWidth: 110, maxWidth: 170, isResizable: true
    },
    {
      key: 'assignedTo', name: 'Assigned To', minWidth: 130, maxWidth: 200,
      onRender: (item: any) => <PersonCell name={item.AssignedTo ? item.AssignedTo.Title : ''} />
    },
    {
      key: 'assignedDate', name: 'Assigned Date',
      minWidth: 110, maxWidth: 140, onRender: (item: any) => dateValue(item.AssignedDate) || '—'
    },
    {
      key: 'returnedDate', name: 'Returned Date',
      minWidth: 110, maxWidth: 140, onRender: (item: any) => dateValue(item.ReturnedDate) || '—'
    },
    {
      key: 'status', name: 'Status',
      minWidth: 90, maxWidth: 110, onRender: (item: any) => <StatusBadge value={item.AssignmentStatus} />
    },
    {
      key: 'actions', name: 'Actions', minWidth: 110, maxWidth: 125,
      onRender: (item: any) => <div style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
        <IconButton
          iconProps={{ iconName: 'View' }}
          title="View assignment"
          ariaLabel="View assignment"
          onClick={() => openView(item)}
        />
        {item.AssignmentStatus !== 'Closed' && <IconButton
          iconProps={{ iconName: 'Edit' }}
          title="Edit assignment"
          ariaLabel="Edit assignment"
          onClick={() => openEdit(item)}
        />}
        <IconButton
          iconProps={{ iconName: 'Delete' }}
          title="Delete assignment"
          ariaLabel="Delete assignment"
          onClick={() => setDeleteTarget(item)}
        />
      </div>
    }
  ];

  const filtered: any[] = items.filter((item: any) => {
    if (!search) { return true; }
    const term: string = search.toLowerCase();
    return [
      item.AssetTag, item.AssetTagSnapshot, item.Title,
      item.AssignedTo ? item.AssignedTo.Title : '',
      item.AssignedBy ? item.AssignedBy.Title : '',
      item.ReceivedBy ? item.ReceivedBy.Title : '',
      item.AssignmentStatus
    ].some((value: any) => String(value || '').toLowerCase().indexOf(term) >= 0);
  });

  return <div className={styles.screen}>
    <div className={styles.header}>
      <div>
        <h2>Asset Assignments</h2>
        <p>Assign available assets to employees and record returns.</p>
        <span>SharePoint list · {items.length} records</span>
      </div>
      <PrimaryButton className='AddButton' text="Add New" iconProps={{ iconName: 'Add' }} onClick={openNew} />
    </div>

    {error && <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')}>{error}</MessageBar>}

    <SearchBox
      className={styles.search}
      placeholder="Search Asset Assignments..."
      value={search}
      onChange={(ev, value) => setSearch(value || '')}
    />

    {loading
      ? <Spinner size={SpinnerSize.large} label="Loading records..." />
      : <DetailsList
          items={filtered}
          columns={columns}
          setKey="AssetAssignments"
          layoutMode={DetailsListLayoutMode.justified}
          selectionMode={SelectionMode.none}
        />}

    {!loading && filtered.length === 0 && <div className={styles.empty}>No records found. Add a new record or adjust your search.</div>}
    <Dialog
      hidden={!dialogOpen}
      onDismiss={() => !saving && setDialogOpen(false)}
      dialogContentProps={{
        type: DialogType.largeHeader,
        title: viewOnly ? 'View Asset Assignment' : (editingId ? 'Edit ' : 'Add ') + 'Asset Assignment'
      }}
      modalProps={{
        isBlocking: saving,
        // styles: { main: { width: 'min(1050px, calc(100vw - 48px))', maxWidth: 1050 } }
      }}
      minWidth={800}
    >
      <div className={styles.formGrid}>
        {fields.map((field: IField) =>
          <div key={field.name} className={field.type === 'multiline' ? styles.fullWidth : ''}>
            {renderField(field)}
          </div>
        )}
      </div>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <DialogFooter>
        {!viewOnly && <PrimaryButton text={saving ? 'Saving...' : 'Save'} onClick={save} disabled={saving} />}
        <DefaultButton text={viewOnly ? 'Close' : 'Cancel'} onClick={() => setDialogOpen(false)} disabled={saving} />
      </DialogFooter>
    </Dialog>

    <Dialog
      hidden={!deleteTarget}
      onDismiss={() => !saving && setDeleteTarget(undefined)}
      dialogContentProps={{
        type: DialogType.normal,
        title: 'Delete Asset Assignment',
        subText: deleteTarget
          ? 'Are you sure you want to delete assignment #' + deleteTarget.Id + '? This action cannot be undone.'
          : ''
      }}
      modalProps={{ isBlocking: saving }}
    >
      <DialogFooter>
        <PrimaryButton
          text={saving ? 'Deleting...' : 'Delete'}
          onClick={confirmDelete}
          disabled={saving}
        />
        <DefaultButton
          text="Cancel"
          onClick={() => setDeleteTarget(undefined)}
          disabled={saving}
        />
      </DialogFooter>
    </Dialog>
  </div>;
};

export const AssetAssignmentsScreen: React.FC = () => <AssetAssignments />;
