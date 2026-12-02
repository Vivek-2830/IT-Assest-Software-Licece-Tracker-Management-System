import * as React from 'react';
import styles from './Shared.module.scss';

type Tone = 'green' | 'blue' | 'amber' | 'red' | 'grey' | 'purple';

const toneMap: { [key: string]: Tone } = {
  available: 'green', active: 'green', approved: 'green', sent: 'green', good: 'green',
  assigned: 'blue', open: 'blue', provisioned: 'blue',
  pending: 'amber', repair: 'amber', fair: 'amber',
  failed: 'red', rejected: 'red', revoked: 'red', expired: 'red', cancelled: 'red', damaged: 'red',
  closed: 'grey', reclaimed: 'grey', retired: 'grey', archived: 'grey', unknown: 'grey'
};

export const StatusBadge: React.FC<{ value?: string }> = ({ value }) => {
  if (!value) { return <span className={styles.dash}>—</span>; }
  const tone: Tone = toneMap[String(value).toLowerCase()] || 'grey';
  return <span className={styles.badge + ' ' + styles[tone]}>{value}</span>;
};

const avatarColors: string[] = ['#1f5fd6', '#0e8f8a', '#7c3aed', '#c2410c', '#be185d', '#4d7c0f', '#0369a1'];

export const PersonCell: React.FC<{ name?: string }> = ({ name }) => {
  if (!name) { return <span className={styles.dash}>—</span>; }
  const parts: string[] = name.trim().split(/\s+/);
  const initials: string = ((parts[0] || '').charAt(0) + (parts.length > 1 ? parts[parts.length - 1].charAt(0) : '')).toUpperCase();
  let hash: number = 0;
  for (let i: number = 0; i < name.length; i++) { hash = (hash * 31 + name.charCodeAt(i)) % 997; }
  return (
    <span className={styles.person}>
      <span className={styles.avatar} style={{ background: avatarColors[hash % avatarColors.length] }}>{initials}</span>
      <span className={styles.personName}>{name}</span>
    </span>
  );
};
