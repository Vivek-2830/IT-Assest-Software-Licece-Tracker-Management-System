import { IPersonValue } from './IAssetAssignment';
export type ActivityOutcome = 'Success' | 'Failure';
export interface IActivityLog {
  Id: number; Title: string; EntityType: string; EntityID: number; ActionName: string;
  PerformedBy?: IPersonValue; ActionTime: string; BeforeSummary?: string; AfterSummary?: string;
  Outcome?: ActivityOutcome; CorrelationID?: string;
}
export type IActivityLogCreate = Omit<IActivityLog, 'Id' | 'PerformedBy'> & { PerformedByEmail?: string };
