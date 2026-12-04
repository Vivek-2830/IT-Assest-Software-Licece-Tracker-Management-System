// import * as React from 'react';
// import {
//   DetailsList, DetailsListLayoutMode, IColumn, SelectionMode, PrimaryButton, DefaultButton,
//   SearchBox, TextField, Dropdown, IDropdownOption, Dialog, DialogType, DialogFooter,
//   MessageBar, MessageBarType, Spinner, SpinnerSize
// } from '@fluentui/react';
// import { NormalPeoplePicker } from '@fluentui/react/lib/Pickers';
// import { IPersonaProps } from '@fluentui/react/lib/Persona';
// import { sp } from '@pnp/sp';
// import { AccessRequestService } from '../../services/AccessRequestService';
// import styles from './AccessRequests.module.scss';
// import { StatusBadge, PersonCell } from '../shared/Shared';

// interface IField {
//   name: string;
//   label: string;
//   type: string;
//   required?: boolean;
//   choices?: string[];
// }

// const fields: IField[] = [
//   { name: 'UserEmail', label: 'User Email', type: 'text', required: true },
//   { name: 'RequestedRole', label: 'Requested Role', type: 'choice', required: true, choices: ['Admin', 'Editor', 'Viewer'] },
//   { name: 'AccessStatus', label: 'Access Status', type: 'choice', required: false, choices: ['Pending', 'Approved', 'Active', 'Rejected', 'Revoked'] },
//   { name: 'RequestedByEmail', label: 'Requested By Email', type: 'people' },
//   { name: 'ApprovedByEmail', label: 'Approved By Email', type: 'people' },
//   { name: 'ProvisionedByEmail', label: 'Provisioned By Email', type: 'people' },
//   { name: 'Notes', label: 'Notes', type: 'multiline' }
// ];

// const emptyValues = (): any => {
//   const result: any = {};
//   fields.forEach((field: IField) => { result[field.name] = ''; });
//   result.AccessStatus = 'Pending';
//   return result;
// };

// const displayDate = (value: any): string => {
//   if (!value) { return ''; }
//   const date: Date = new Date(value);
//   return isNaN(date.getTime()) ? '' : date.toLocaleDateString();
// };

// export const AccessRequests: React.FC = () => {
//   const [items, setItems] = React.useState<any[]>([]);
//   const [loading, setLoading] = React.useState<boolean>(true);
//   const [saving, setSaving] = React.useState<boolean>(false);
//   const [error, setError] = React.useState<string>('');
//   const [search, setSearch] = React.useState<string>('');
//   const [dialogOpen, setDialogOpen] = React.useState<boolean>(false);
//   const [editingId, setEditingId] = React.useState<number | undefined>(undefined);
//   const [values, setValues] = React.useState<any>(emptyValues());

//   const loadItems = async (): Promise<void> => {
//     setLoading(true);
//     setError('');
//     try {
//       setItems(await AccessRequestService.getAll());
//     } catch (e) {
//       setError(e && (e as any).message ? (e as any).message : 'Unable to load Access Requests. Check the list columns and permissions.');
//     } finally {
//       setLoading(false);
//     }
//   };

//   React.useEffect(() => { loadItems(); }, []);

//   const resolvePeople = async (filterText: string): Promise<IPersonaProps[]> => {
//     const term: string = (filterText || '').trim();
//     if (term.length < 2) { return []; }
//     const safeTerm: string = term.replace(/'/g, "''");
//     try {
//       const users: any[] = await sp.web.siteUsers
//         .filter("substringof('" + safeTerm + "',Title) or substringof('" + safeTerm + "',Email)")
//         .top(10)
//         .get();
//       return users.map((user: any) => ({
//         text: user.Title,
//         secondaryText: user.Email || user.LoginName,
//         id: String(user.Id)
//       } as IPersonaProps));
//     } catch (e) {
//       return [];
//     }
//   };

//   const openNew = (): void => {
//     setEditingId(undefined);
//     setValues(emptyValues());
//     setError('');
//     setDialogOpen(true);
//   };

//   const openEdit = (item: any): void => {
//     const next: any = emptyValues();
//     fields.forEach((field: IField) => {
//       const value: any = item[field.name];
//       next[field.name] = value === null || value === undefined ? '' : value;
//     });
//     next.RequestedByEmail = item.RequestedByEmail && item.RequestedByEmail.EMail ? item.RequestedByEmail.EMail : '';
//     next.ApprovedByEmail = item.ApprovedBy && item.ApprovedBy.EMail ? item.ApprovedBy.EMail : '';
//     next.ProvisionedByEmail = item.ProvisionedBy && item.ProvisionedBy.EMail ? item.ProvisionedBy.EMail : '';
//     setEditingId(item.Id);
//     setValues(next);
//     setError('');
//     setDialogOpen(true);
//   };

//   const save = async (): Promise<void> => {
//     for (let i: number = 0; i < fields.length; i++) {
//       const field: IField = fields[i];
//       if (field.required && (!values[field.name] || String(values[field.name]).trim() === '')) {
//         setError(field.label + ' is required.');
//         return;
//       }
//     }
//     setSaving(true);
//     setError('');
//     try {
//       if (editingId !== undefined) {
//         await AccessRequestService.update(editingId, values);
//       } else {
//         await AccessRequestService.create(values);
//       }
//       setDialogOpen(false);
//       await loadItems();
//     } catch (e) {
//       setError(e && (e as any).message ? (e as any).message : 'Unable to save Access Requests.');
//     } finally {
//       setSaving(false);
//     }
//   };

//   const renderPeoplePicker = (field: IField, value: string): JSX.Element => {
//     const selected: IPersonaProps[] = value ? [{ text: value, secondaryText: value }] : [];
//     return (
//       <div className={styles.peopleField}>
//         <label className={styles.peopleLabel}>{field.label}</label>
//         <NormalPeoplePicker
//           onResolveSuggestions={resolvePeople}
//           selectedItems={selected}
//           onChange={(people?: IPersonaProps[]) => {
//             const selectedPerson: IPersonaProps | undefined = people && people.length ? people[0] : undefined;
//             setValues((previous: any) => ({
//               ...previous,
//               [field.name]: selectedPerson ? (selectedPerson.secondaryText || selectedPerson.text || '') : ''
//             }));
//           }}
//           itemLimit={1}
//           resolveDelay={300}
//           pickerSuggestionsProps={{
//             suggestionsHeaderText: 'People',
//             noResultsFoundText: 'No people found'
//           }}
//         />
//       </div>
//     );
//   };

//   const renderField = (field: IField): JSX.Element => {
//     const value: any = values[field.name];
//     if (field.type === 'choice') {
//       const options: IDropdownOption[] = (field.choices || []).map((choice: string) => ({ key: choice, text: choice }));
//       return (
//         <Dropdown
//           label={field.label}
//           required={!!field.required}
//           selectedKey={value || undefined}
//           options={options}
//           onChange={(event, option) => {
//             setValues((previous: any) => ({ ...previous, [field.name]: option ? String(option.key) : '' }));
//           }}
//         />
//       );
//     }
//     if (field.type === 'people') {
//       return renderPeoplePicker(field, value || '');
//     }
//     return (
//       <TextField
//         label={field.label}
//         required={!!field.required}
//         multiline={field.type === 'multiline'}
//         rows={field.type === 'multiline' ? 3 : undefined}
//         value={value === undefined || value === null ? '' : String(value)}
//         onChange={(event, nextValue) => {
//           setValues((previous: any) => ({ ...previous, [field.name]: nextValue || '' }));
//         }}
//       />
//     );
//   };

//   const columns: IColumn[] = [
//     { key: 'id', name: 'ID', fieldName: 'Id', minWidth: 45, maxWidth: 55 },
//     { key: 'email', name: 'User Email', fieldName: 'UserEmail', minWidth: 160, isResizable: true },
//     { key: 'role', name: 'Requested Role', fieldName: 'RequestedRole', minWidth: 100 },
//     { key: 'status', name: 'Access Status', minWidth: 110, onRender: (item: any) => <StatusBadge value={item.AccessStatus} /> },
//     { key: 'requestedBy', name: 'Requested By', minWidth: 150, onRender: (item: any) => <PersonCell name={item.RequestedBy ? item.RequestedBy.Title : ''} /> },
//     { key: 'approvedBy', name: 'Approved By', minWidth: 150, onRender: (item: any) => <PersonCell name={item.ApprovedBy ? item.ApprovedBy.Title : ''} /> },
//     { key: 'approvedOn', name: 'Approved On', minWidth: 110, onRender: (item: any) => displayDate(item.ApprovedOn) },
//     { key: 'provisionedBy', name: 'Provisioned By', minWidth: 150, onRender: (item: any) => <PersonCell name={item.ProvisionedBy ? item.ProvisionedBy.Title : ''} /> },
//     { key: 'provisionedOn', name: 'Provisioned On', minWidth: 110, onRender: (item: any) => displayDate(item.ProvisionedOn) },
//     { key: 'actions', name: 'Actions', minWidth: 80, maxWidth: 90, onRender: (item: any) => <DefaultButton text="Edit" onClick={() => openEdit(item)} /> }
//   ];

//   const filtered: any[] = items.filter((item: any) => {
//     if (!search) { return true; }
//     const term: string = search.toLowerCase();
//     const personText: string = [
//       item.RequestedByEmail ? item.RequestedByEmail.Title : '',
//       item.ApprovedBy ? item.ApprovedBy.Title : '',
//       item.ProvisionedBy ? item.ProvisionedBy.Title : ''
//     ].join(' ');
//     return [item.UserEmail, item.RequestedRole, item.AccessStatus, personText]
//       .join(' ').toLowerCase().indexOf(term) >= 0;
//   });

//   return (
//     <div className={styles.screen}>
//       <div className={styles.header}>
//         <div>
//           <h2>Access Requests</h2>
//           <p>Review requested application roles and track approval/provisioning status.</p>
//           <span>SharePoint list · {items.length} records</span>
//         </div>
//         <PrimaryButton text="Add New" iconProps={{ iconName: 'Add' }} onClick={openNew} />
//       </div>
//       {error && <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError('')}>{error}</MessageBar>}
//       <SearchBox className={styles.search} placeholder="Search Access Requests..." value={search} onChange={(event, value) => setSearch(value || '')} />
//       {loading ? (
//         <Spinner size={SpinnerSize.large} label="Loading records..." />
//       ) : (
//         <DetailsList
//           items={filtered}
//           columns={columns}
//           setKey="AccessRequests"
//           layoutMode={DetailsListLayoutMode.fixedColumns}
//           selectionMode={SelectionMode.none}
//         />
//       )}
//       {!loading && filtered.length === 0 && <div className={styles.empty}>No records found. Add a new record or adjust your search.</div>}
//       <Dialog
//         hidden={!dialogOpen}
//         onDismiss={() => { if (!saving) { setDialogOpen(false); } }}
//         dialogContentProps={{ type: DialogType.largeHeader, title: (editingId !== undefined ? 'Edit ' : 'Add ') + 'Access Request' }}
//         modalProps={{ isBlocking: saving, 
//           // styles: { main: { width: 'min(1050px, calc(100vw - 48px))', maxWidth: 1050 } } 
//         }}
//         minWidth={800}
//       >
//         <div className={styles.formGrid}>
//           {fields.map((field: IField) => (
//             <div key={field.name} className={field.type === 'multiline' ? styles.fullWidth : ''}>
//               {renderField(field)}
//             </div>
//           ))}
//         </div>
//         {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
//         <DialogFooter>
//           <PrimaryButton text={saving ? 'Saving...' : 'Save'} onClick={save} disabled={saving} />
//           <DefaultButton text="Cancel" onClick={() => setDialogOpen(false)} disabled={saving} />
//         </DialogFooter>
//       </Dialog>
//     </div>
//   );
// };

// export const AccessRequestsScreen: React.FC = () => <AccessRequests />;
