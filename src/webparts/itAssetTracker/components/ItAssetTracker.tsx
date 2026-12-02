import * as React from 'react';
import './styles/style.css';
import { Icon } from '@fluentui/react';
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

interface INavItem { key: string; text: string; icon: string; }
interface INavGroup { 
  // label: string; 
  items: INavItem[]; }

const nav: INavGroup[] = [
  { 
    // label: 'Overview',
     items: [{ key: 'dashboard', text: 'Dashboard', icon: 'ViewDashboard' }] },
  { 
    // label: 'Hardware',
     items: [
    { key: 'assets', text: 'IT Assets', icon: 'Devices2' },
    { key: 'asset-assignments', text: 'Asset Assignments', icon: 'Assign' }
  ] },
  { 
    // label: 'Software', 
    items: [
    { key: 'licences', text: 'Software Licences', icon: 'Certificate' },
    { key: 'licence-assignments', text: 'Licence Assignments', icon: 'Permissions' }
  ] },
  { 
    // label: 'Governance', 
    items: [
    { key: 'access', text: 'Access Requests', icon: 'Shield' },
    { key: 'reminders', text: 'Reminder Log', icon: 'Ringer' }
    // { key: 'activity', text: 'Activity Log', icon: 'History' },
    // { key: 'documents', text: 'Documents', icon: 'Documentation' },
    // { key: 'settings', text: 'App Settings', icon: 'Settings' }
  ] }
];

const renderScreen = (key: string, assetStatus: string): JSX.Element => {
  switch (key) {
    case 'assets': return <Assets initialStatus={assetStatus} />;
    case 'asset-assignments': return <AssetAssignmentsScreen />;
    case 'licences': return <SoftwareLicencesScreen />;
    case 'licence-assignments': return <LicenceAssignmentsScreen />;
    case 'access': return <AccessRequestsScreen />;
    case 'reminders': return <ReminderLogScreen />;
    // case 'activity': return <ActivityLogScreen />;
    // case 'documents': return <DocumentsScreen />;
    // case 'settings': return <AppSettingsScreen />;
    default: return <div />;
  }
};

const ITAssetTracker: React.FC<IITAssetTrackerProps> = (props: IITAssetTrackerProps) => {
  const [active, setActive] = React.useState<string>('dashboard');
  const [assetStatus, setAssetStatus] = React.useState<string>('All');

  const navigateToAssets = (status: string): void => {
    setAssetStatus(status);
    setActive('assets');
  };

  return (
    <div className={styles.itAssetTracker}>
      <aside className={styles.sidebar}>
        <div className={styles.brand}>
          <span className={styles.brandMark}><Icon iconName="Devices2" /></span>
          <span className={styles.brandText}>
            <strong>Asset Tracker</strong>
            <small>IT Operations</small>
          </span>
        </div>
        <nav className={styles.nav} aria-label="IT Asset Tracker navigation">
          {nav.map((group: INavGroup) => (
            <div className={styles.navGroup} 
            // key={group.label}
            >
              <div className={styles.navLabel}>
                {/* {group.label} */}
                </div>
              {group.items.map((item: INavItem) => (
                <button
                  key={item.key}
                  type="button"
                  className={styles.navItem + (active === item.key ? ' ' + styles.navActive : '')}
                  aria-current={active === item.key ? 'page' : undefined}
                  onClick={() => {
                    if (item.key === 'assets') { setAssetStatus('All'); }
                    setActive(item.key);
                  }}
                >
                  <Icon iconName={item.icon} className={styles.navIcon} />
                  <span>{item.text}</span>
                </button>
              ))}
            </div>
          ))}
        </nav>
      </aside>
      <main className={styles.content} key={active + '-' + assetStatus}>
          {active === 'dashboard' ? <Dashboard onNavigate={navigateToAssets} /> : renderScreen(active, assetStatus)}
        </main>
    </div>
  );
};
export default ITAssetTracker;
