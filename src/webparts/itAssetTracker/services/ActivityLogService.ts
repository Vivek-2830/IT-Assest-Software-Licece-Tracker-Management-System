import { SharePointService } from './SharePointService';
import { IActivityLog } from '../models/IActivityLog';
export const ACTIVITY_LOG_LIST: string = 'Activity_Log';
export class ActivityLogService {
  public static async getAll(): Promise<IActivityLog[]> {
    return await SharePointService.getList(ACTIVITY_LOG_LIST).items.select('Id','Title','EntityType','EntityID','ActionName',
      'PerformedBy/Id','PerformedBy/Title','PerformedBy/EMail','ActionTime','BeforeSummary','AfterSummary','Outcome','CorrelationID')
      .expand('PerformedBy').top(5000).orderBy('ActionTime', false).get();
  }
  public static async write(values: any): Promise<void> {
    if (!values.Title || !values.EntityType || !values.ActionName) { throw new Error('Activity title, entity type and action name are required.'); }
    const payload: any = { Title: values.Title, EntityType: values.EntityType, EntityID: Number(values.EntityID || 0),
      ActionName: values.ActionName, ActionTime: values.ActionTime ? new Date(values.ActionTime).toISOString() : new Date().toISOString(),
      BeforeSummary: values.BeforeSummary || '', AfterSummary: values.AfterSummary || '', Outcome: values.Outcome || 'Success', CorrelationID: values.CorrelationID || '' };
    if (values.PerformedByEmail) { payload.PerformedById = await SharePointService.ensureUser(values.PerformedByEmail); }
    await SharePointService.getList(ACTIVITY_LOG_LIST).items.add(payload);
  }
  // Audit rows are append-only: intentionally no update or delete method.
}
