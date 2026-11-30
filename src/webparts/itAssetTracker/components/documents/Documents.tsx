// import * as React from 'react';
// import { DetailsList, DetailsListLayoutMode, IColumn, SelectionMode, PrimaryButton, TextField, Dropdown, IDropdownOption,
//   MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
// // import { DocumentService } from '../../services/DocumentService';
// import { IDocument } from '../../models/IDocument';
// import styles from './Documents.module.scss';
// export const DocumentsScreen: React.FC = () => {
//   const [items,setItems] = React.useState<IDocument[]>([]); const [loading,setLoading] = React.useState<boolean>(true);
//   const [uploading,setUploading] = React.useState<boolean>(false); const [error,setError] = React.useState<string>('');
//   const [entityType,setEntityType] = React.useState<string>('Asset'); const [itemId,setItemId] = React.useState<string>('');
//   const [docType,setDocType] = React.useState<string>('Invoice'); const [file,setFile] = React.useState<File | undefined>(undefined);
//   const load = async (): Promise<void> => { setLoading(true); try { setItems(await DocumentService.getAll()); } catch(e) { setError(e && e.message ? e.message : 'Unable to load document library.'); } finally { setLoading(false); } };
//   React.useEffect(() => { load(); }, []);
//   const upload = async (): Promise<void> => { if (!file) { setError('Choose a file first.'); return; }
//     if (!itemId || Number(itemId) < 1) { setError('Enter a valid related item ID.'); return; }
//     setUploading(true); setError(''); try { await DocumentService.upload(file,entityType,Number(itemId),docType); setFile(undefined); await load(); }
//     catch(e) { setError(e && e.message ? e.message : 'Upload failed.'); } finally { setUploading(false); }
//   };
//   const columns: IColumn[] = [
//     {key:'name',name:'Document',fieldName:'Name',minWidth:200,isResizable:true},
//     {key:'modified',name:'Last Modified',fieldName:'TimeLastModified',minWidth:150},
//     {key:'size',name:'Size (bytes)',fieldName:'Length',minWidth:100},
//     {key:'url',name:'Open',minWidth:80,onRender:(item: IDocument) => <a href={item.ServerRelativeUrl} target="_blank" rel="noreferrer">Open file</a>}
//   ];
//   const entityOptions: IDropdownOption[] = ['Asset','Assignment','Licence','Licence Allocation','Access Request'].map(x=>({key:x,text:x}));
//   const typeOptions: IDropdownOption[] = ['Invoice','Warranty','Contract','Purchase Order','Other'].map(x=>({key:x,text:x}));
//   return <div className={styles.screen}><div className={styles.header}><div><h2>Documents</h2><p>Invoices, warranties, contracts and supporting IT asset files.</p><span>Library: ITAM_Documents · {items.length} files</span></div></div>
//     {error && <MessageBar messageBarType={MessageBarType.error} onDismiss={()=>setError('')}>{error}</MessageBar>}
//     <div className={styles.uploadPanel}><h3>Upload document</h3><div className={styles.formGrid}>
//       <Dropdown label="Related Entity" selectedKey={entityType} options={entityOptions} onChange={(e,o)=>setEntityType(String(o.key))}/>
//       <TextField label="Related Item ID" type="number" value={itemId} onChange={(e,v)=>setItemId(v||'')}/>
//       <Dropdown label="Document Type" selectedKey={docType} options={typeOptions} onChange={(e,o)=>setDocType(String(o.key))}/>
//       <div><label className={styles.fileLabel}>Select File</label><input type="file" onChange={e=>setFile(e.target.files && e.target.files[0] ? e.target.files[0] : undefined)}/></div>
//     </div><PrimaryButton text={uploading?'Uploading...':'Upload Document'} onClick={upload} disabled={uploading || !file}/></div>
//     {loading ? <Spinner size={SpinnerSize.large} label="Loading documents..."/> : <DetailsList items={items} columns={columns} layoutMode={DetailsListLayoutMode.justified} selectionMode={SelectionMode.none}/>}
//   </div>;
// };
