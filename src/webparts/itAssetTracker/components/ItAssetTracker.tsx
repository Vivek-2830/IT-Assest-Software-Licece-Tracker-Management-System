import * as React from 'react';
import './styles/style.css';
import { Pivot, PivotItem } from '@fluentui/react';
import { Dashboard } from './dashboard/Dashboard';
import { Assets } from './assets/Assets';
import { AssetAssignmentsScreen } from './assetAssignments/AssetAssignments';
import { SoftwareLicencesScreen } from './softwareLicences/SoftwareLicences';
import { LicenceAssignmentsScreen } from './licenceAssignments/LicenceAssignments';
import { AccessRequestsScreen } from './accessRequests/AccessRequests';
// import { ActivityLogScreen } from './activityLog/ActivityLog';
// import { AppSettingsScreen } from './appSettings/AppSettings';
import { ReminderLogScreen } from './reminderLog/ReminderLog';
// import { DocumentsScreen } from './documents/Documents';
import styles from './ItAssetTracker.module.scss';
import { IITAssetTrackerProps } from './IItAssetTrackerProps';
import '@pnp/sp/fields';

const ITAssetTracker: React.FC<IITAssetTrackerProps> = (props: IITAssetTrackerProps) => (
  <div className={styles.itAssetTracker}>
    <div className={styles.header}><div><div className={styles.eyebrow}>IT OPERATIONS</div>
      <h1>IT Asset Tracker</h1><p>Manage company assets, assignments, software licences and access.</p></div></div>
    <Pivot aria-label="IT Asset Tracker navigation" className={styles.pivot}>
      <PivotItem headerText="Dashboard" itemKey="dashboard"><Dashboard /></PivotItem>
      <PivotItem headerText="IT Assets" itemKey="assets"><Assets /></PivotItem>
      <PivotItem headerText="Asset Assignments" itemKey="asset-assignments"><AssetAssignmentsScreen /></PivotItem>
      <PivotItem headerText="Software Licences" itemKey="licences"><SoftwareLicencesScreen /></PivotItem>
      <PivotItem headerText="Licence Assignments" itemKey="licence-assignments"><LicenceAssignmentsScreen /></PivotItem>
      <PivotItem headerText="Access Requests" itemKey="access"><AccessRequestsScreen /></PivotItem>
      {/* <PivotItem headerText="Activity Log" itemKey="activity"><ActivityLogScreen /></PivotItem>
      <PivotItem headerText="App Settings" itemKey="settings"><AppSettingsScreen /></PivotItem> */}
      <PivotItem headerText="Reminder Log" itemKey="reminders"><ReminderLogScreen /></PivotItem>
      {/* <PivotItem headerText="Documents" itemKey="documents"><DocumentsScreen /></PivotItem> */}
    </Pivot>
  </div>
);
export default ITAssetTracker;
