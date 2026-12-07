import { SharePointService } from './SharePointService';
import { AssetService } from './AssetService';
import { IAssetDashboardMetrics } from '../models/IAsset';

export class DashboardService {
  public static async getMetrics(): Promise<IAssetDashboardMetrics> {
    const assetMetrics: any = await AssetService.getDashboardMetrics();
    let activeLicences: number | null = null;
    let licenceExpiryReminderCount: number = 0;

    try {
      const list: any = SharePointService.getList('Software_Licences');
      const rows: any[] = await list.items
        .select('Id', 'LicenceStatus')
        .filter("LicenceStatus eq 'Active'")
        .top(5000)
        .get();
      activeLicences = rows.length;
    } catch (error) {
      // Licence list may not yet exist; dashboard's asset metrics remain available.
      activeLicences = null;
    }

    try {
      // Count licence-related reminder records created in the Reminder_Log list.
      // EntityType is the discriminator used to separate licence reminders from asset reminders.
      const reminderList: any = SharePointService.getList('Reminder_Log');
      const reminderRows: any[] = await reminderList.items
        .select('Id', 'EntityType')
        .filter("EntityType eq 'Licence'")
        .top(5000)
        .get();
      licenceExpiryReminderCount = reminderRows.length;
    } catch (error) {
      // Keep the dashboard available if Reminder_Log is not provisioned or access is unavailable.
      licenceExpiryReminderCount = 0;
    }

    return {
      totalAssets: assetMetrics.totalAssets,
      availableAssets: assetMetrics.availableAssets,
      assignedAssets: assetMetrics.assignedAssets,
      repairAssets: assetMetrics.repairAssets,
      retiredAssets: assetMetrics.retiredAssets,
      // Retain the existing model property to avoid requiring an IAsset model change.
      // Its dashboard meaning is now the number of licence expiry reminders.
      warrantiesDue: licenceExpiryReminderCount,
      activeLicences: activeLicences
    };
  }
}
