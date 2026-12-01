// import * as React from 'react';
// import { DetailsList, DetailsListLayoutMode, IColumn, SelectionMode, SearchBox, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
// import { ActivityLogService } from '../../services/ActivityLogService';
// import { IActivityLog } from '../../models/IActivityLog';
// import styles from './ActivityLog.module.scss';
// export const ActivityLog: React.FC = () => {
//   const [items,setItems] = React.useState<IActivityLog[]>([]);
//   const [loading,setLoading] = React.useState<boolean>(true);
//   const [error,setError] = React.useState<string>('');
//   const [search,setSearch] = React.useState<string>('');
//   const load = async (): Promise<void> => { setLoading(true); setError(''); try { setItems(await ActivityLogService.getAll()); }
//     catch(e) { setError(e && e.message ? e.message : 'Unable to load Activity_Log.'); } finally { setLoading(false); } };
//   React.useEffect(() => { load(); }, []);
//   const columns: IColumn[] = [
//     {key:'id',name:'ID',fieldName:'Id',minWidth:45,maxWidth:55},
//     {key:'title',name:'Activity',fieldName:'Title',minWidth:150,isResizable:true},
//     {key:'entity',name:'Entity',fieldName:'EntityType',minWidth:100},
//     {key:'entityId',name:'Entity ID',fieldName:'EntityID',minWidth:75},
//     {key:'action',name:'Action',fieldName:'ActionName',minWidth:120,isResizable:true},
//     {key:'by',name:'Performed By',minWidth:140,onRender:(item:IActivityLog)=>item.PerformedBy ? (item.PerformedBy.Title || item.PerformedBy.EMail) : ''},
//     {key:'time',name:'Action Time',fieldName:'ActionTime',minWidth:150},
//     {key:'outcome',name:'Outcome',fieldName:'Outcome',minWidth:90}
//   ];
//   const filtered: IActivityLog[] = items.filter((item:IActivityLog)=>!search || [item.Title,item.EntityType,item.ActionName,item.Outcome,item.PerformedBy && item.PerformedBy.EMail]
//     .join(' ').toLowerCase().indexOf(search.toLowerCase()) >= 0);
//   return <div className={styles.screen}><div className={styles.header}><div><h2>Activity Log</h2><p>Read-only audit history for asset, licence, access and settings events.</p><span>Activity_Log · {items.length} records</span></div></div>
//     {error && <MessageBar messageBarType={MessageBarType.error} onDismiss={()=>setError('')}>{error}</MessageBar>}
//     <SearchBox className={styles.search} placeholder="Search activity history..." value={search} onChange={(e,v)=>setSearch(v||'')}/>
//     {loading ? <Spinner size={SpinnerSize.large} label="Loading audit history..."/> : <DetailsList items={filtered} columns={columns} setKey="activity-log" layoutMode={DetailsListLayoutMode.justified} selectionMode={SelectionMode.none}/>}
//   </div>;
// };
// export const ActivityLogScreen: React.FC = () => <ActivityLog />;
