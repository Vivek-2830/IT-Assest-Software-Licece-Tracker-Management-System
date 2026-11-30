export type ReminderEntityType = 'Licence' | 'Warranty';
export type ReminderSendStatus = 'Pending' | 'Sent' | 'Failed';
export interface IReminderLog {
  Id: number; Title: string; EntityType: ReminderEntityType; EntityID: number;
  ExpiryDate: string; ThresholdDays: number; SentOn?: string;
  SendStatus: ReminderSendStatus; ErrorMessage?: string;
}
export type IReminderLogFormValues = Omit<IReminderLog, 'Id'>;
