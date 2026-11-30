import { IPersonValue } from './IAssetAssignment';
export interface IAppSetting {
  Id: number; Title: string; SettingValue: string; ModifiedBy?: IPersonValue;
}
export type IAppSettingFormValues = Omit<IAppSetting, 'Id' | 'ModifiedBy'>;
