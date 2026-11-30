import { SharePointService } from './SharePointService';
import { IReminderLog } from '../models/IReminderLog';
export const REMINDER_LOG_LIST: string = 'Reminder_Log';
export class ReminderLogService {
  public static async getAll(): Promise<IReminderLog[]> {
    return await SharePointService.getList(REMINDER_LOG_LIST).items.top(5000).orderBy('Id', false).get();
  }
  public static async create(values: any): Promise<void> {
    if (!values.Title || !values.EntityType || !values.EntityID || !values.ExpiryDate || values.ThresholdDays === '') { throw new Error('Reminder key, entity, ID, expiry date and threshold are required.'); }
    const key: string = String(values.Title).trim();
    const duplicate: any[] = await SharePointService.getList(REMINDER_LOG_LIST).items.filter("Title eq '" + key.replace(/'/g,"''") + "'").select('Id').top(1).get();
    if (duplicate.length) { throw new Error('A reminder with this unique key already exists.'); }
    await SharePointService.getList(REMINDER_LOG_LIST).items.add({ Title: key, EntityType: values.EntityType, EntityID: Number(values.EntityID),
      ExpiryDate: new Date(values.ExpiryDate).toISOString(), ThresholdDays: Number(values.ThresholdDays), SentOn: values.SentOn ? new Date(values.SentOn).toISOString() : null,
      SendStatus: values.SendStatus || 'Pending', ErrorMessage: values.ErrorMessage || '' });
  }
  public static async update(id: number, values: any): Promise<void> {
    const current: any = await SharePointService.getList(REMINDER_LOG_LIST).items.getById(id).select('Id','SendStatus').get();
    if (current.SendStatus === 'Sent') { throw new Error('Sent reminder log entries are immutable.'); }
    if (values.Title) {
      const duplicates: any[] = await SharePointService.getList(REMINDER_LOG_LIST).items.filter("Title eq '" + String(values.Title).replace(/'/g,"''") + "'").select('Id').top(5).get();
      if (duplicates.some((r: any) => r.Id !== id)) { throw new Error('This reminder unique key already exists.'); }
    }
    await SharePointService.getList(REMINDER_LOG_LIST).items.getById(id).update({
      Title: values.Title, EntityType: values.EntityType, EntityID: Number(values.EntityID),
      ExpiryDate: values.ExpiryDate ? new Date(values.ExpiryDate).toISOString() : null,
      ThresholdDays: Number(values.ThresholdDays), SendStatus: values.SendStatus || 'Pending',
      SentOn: values.SentOn ? new Date(values.SentOn).toISOString() : null, ErrorMessage: values.ErrorMessage || '' });
  }
}
