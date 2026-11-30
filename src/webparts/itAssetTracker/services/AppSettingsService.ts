import { SharePointService } from './SharePointService';
import { IAppSetting } from '../models/IAppSetting';
import { sp } from '@pnp/sp';
export const APP_SETTINGS_LIST: string = 'App_Settings';
export class AppSettingsService {
  public static async getAll(): Promise<IAppSetting[]> {
    return await SharePointService.getList(APP_SETTINGS_LIST).items.select('Id','Title','SettingValue','ModifiedBy/Id','ModifiedBy/Title','ModifiedBy/EMail')
      .expand('ModifiedBy').top(5000).orderBy('Title', true).get();
  }
  public static async create(values: any): Promise<void> {
    const key: string = String(values.Title || '').trim();
    if (!key || values.SettingValue === undefined || values.SettingValue === '') { throw new Error('Setting key and value are required.'); }
    const escaped: string = key.replace(/'/g,"''");
    const found: any[] = await SharePointService.getList(APP_SETTINGS_LIST).items.filter("Title eq '" + escaped + "'").select('Id').top(1).get();
    if (found.length) { throw new Error('This setting key already exists. Edit the existing setting instead.'); }
    const user: any = await sp.web.currentUser.get();
    await SharePointService.getList(APP_SETTINGS_LIST).items.add({ Title: key, SettingValue: String(values.SettingValue), ModifiedById: user.Id });
  }
  public static async update(id: number, values: any): Promise<void> {
    if (!values.Title || values.SettingValue === undefined || values.SettingValue === '') { throw new Error('Setting key and value are required.'); }
    const found: any[] = await SharePointService.getList(APP_SETTINGS_LIST).items.filter("Title eq '" + String(values.Title).replace(/'/g,"''") + "'").select('Id').top(5).get();
    if (found.some((r: any) => r.Id !== id)) { throw new Error('This setting key already exists.'); }
    const user: any = await sp.web.currentUser.get();
    await SharePointService.getList(APP_SETTINGS_LIST).items.getById(id).update({ Title: String(values.Title).trim(), SettingValue: String(values.SettingValue), ModifiedById: user.Id });
  }
}
