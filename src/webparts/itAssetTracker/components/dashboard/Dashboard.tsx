import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize, Icon } from '@fluentui/react';
import { DashboardService } from '../../services/DashboardService';
import { IAssetDashboardMetrics } from '../../models/IAsset';
import styles from './Dashboard.module.scss';

const initialMetrics: IAssetDashboardMetrics = {
  totalAssets: 0, availableAssets: 0, assignedAssets: 0,
  repairAssets: 0, retiredAssets: 0, activeLicences: null, warrantiesDue: 0
};

interface IDashboardProps {
  onNavigate: (screen: string, assetStatus?: string) => void;
}

export const Dashboard: React.FC<IDashboardProps> = (props: IDashboardProps) => {
  const [metrics, setMetrics] = React.useState<IAssetDashboardMetrics>(initialMetrics);
  const [loading, setLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string>('');

  const load = React.useCallback(async () => {
    setLoading(true);
    setError('');
    try {
      setMetrics(await DashboardService.getMetrics());
    } catch (e) {
      setError(e && e.message ? e.message : 'Unable to load dashboard. Check SharePoint list names and permissions.');
    } finally {
      setLoading(false);
    }
  }, []);

  React.useEffect(() => { load(); }, [load]);

  const cards: any[] = [
    { title: 'Total Assets', value: metrics.totalAssets, icon: 'Devices2', color: '#1f5fd6', assetStatus: 'All' },
    { title: 'Available', value: metrics.availableAssets, icon: 'SkypeCheck', color: '#0f7a43', assetStatus: 'Available' },
    { title: 'Assigned', value: metrics.assignedAssets, icon: 'Contact', color: '#6d34c9', assetStatus: 'Assigned' },
    { title: 'In Repair', value: metrics.repairAssets, icon: 'Repair', color: '#c2750a', assetStatus: 'Repair' },
    { title: 'Active Licences', value: metrics.activeLicences === null ? '—' : metrics.activeLicences, icon: 'Permissions', color: '#0e8f8a', targetScreen: 'licences' },
    { title: 'Licence expiry reminders', value: metrics.warrantiesDue, icon: 'Calendar', color: '#c8452d', targetScreen: 'reminders' }
  ];

  const segments: any[] = [
    { label: 'Available', value: metrics.availableAssets, color: '#16a34a' },
    { label: 'Assigned', value: metrics.assignedAssets, color: '#2563eb' },
    { label: 'In repair', value: metrics.repairAssets, color: '#f59e0b' },
    { label: 'Retired', value: metrics.retiredAssets, color: '#94a3b8' }
  ];
  const segmentTotal: number = segments.reduce((sum: number, seg: any) => sum + seg.value, 0);
  const pct = (value: number): number => segmentTotal ? Math.round((value / segmentTotal) * 100) : 0;
  const hasLicenceExpiryReminders: boolean = metrics.warrantiesDue > 0;

  return (
    <div className={styles.dashboard}>
      <div className={styles.sectionHeading}>
        <div><h2>Overview</h2><p>Current asset and licence position at a glance.</p></div>
        <button className={styles.refreshButton} onClick={load} type="button" disabled={loading}>
          <Icon iconName="Refresh" /> Refresh
        </button>
      </div>

      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}

      {loading ? (
        <div className={styles.loading}><Spinner size={SpinnerSize.large} label="Loading dashboard..." /></div>
      ) : (
        <>
          <div className={styles.metricGrid}>
            {cards.map((card: any) => {
              const cardContent: JSX.Element = (
                <>
                  <span className={styles.metricIcon} style={{ color: card.color, background: card.color + '14' }}><Icon iconName={card.icon} /></span>
                  <div className={styles.metricBody}>
                    <div className={styles.metricLabel}>{card.title}</div>
                    <div className={styles.metricValue}>{card.value}</div>
                  </div>
                </>
              );
              return card.assetStatus !== undefined || card.targetScreen !== undefined ? (
                <button
                  type="button"
                  className={styles.metricCard}
                  key={card.title}
                  onClick={() => card.assetStatus !== undefined
                    ? props.onNavigate('assets', card.assetStatus)
                    : props.onNavigate(card.targetScreen)}
                  aria-label={card.assetStatus !== undefined
                    ? 'Open IT Assets: ' + card.title
                    : 'Open ' + card.title}
                >
                  {cardContent}
                </button>
              ) : (
                <div className={styles.metricCard} key={card.title}>{cardContent}</div>
              );
            })}
          </div>

          <div className={styles.bottomGrid}>
            <div className={styles.panel}>
              <div className={styles.panelHead}><h3>Asset status</h3><span>{segmentTotal} tracked</span></div>
              <div className={styles.bar} role="img" aria-label="Asset status distribution">
                {segmentTotal > 0 && segments.map((seg: any) => seg.value > 0 && (
                  <span key={seg.label} className={styles.barSeg} style={{ width: pct(seg.value) + '%', background: seg.color }} title={seg.label + ': ' + seg.value} />
                ))}
              </div>
              <div className={styles.legend}>
                {segments.map((seg: any) => (
                  <div className={styles.legendRow} key={seg.label}>
                    <span className={styles.dot} style={{ background: seg.color }} />
                    <span className={styles.legendLabel}>{seg.label}</span>
                    <strong>{seg.value}</strong>
                    <span className={styles.legendPct}>{pct(seg.value)}%</span>
                  </div>
                ))}
              </div>
            </div>

            <div className={styles.panel + ' ' + (hasLicenceExpiryReminders ? styles.panelWarn : styles.panelOk)}>
              <div className={styles.panelHead}><h3>Attention required</h3></div>
              <div className={styles.attentionNumber}>{metrics.warrantiesDue}</div>
              <p>{hasLicenceExpiryReminders
                ? 'Licence expiry reminders are recorded. Review the 7-day and 15-day reminders in Reminder Log.'
                : 'No licence expiry reminders are currently recorded in Reminder Log.'}</p>
            </div>
          </div>
        </>
      )}
    </div>
  );
};
