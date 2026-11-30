import { IPersonValue } from './IAssetAssignment';
export type AllocationStatus = 'Open' | 'Reclaimed';
export interface ILicenceAssignment {
  Id: number; Title: string; LicenceID: number; LicenceIDId?: number; LicenceCodeSnapshot: string;
  TargetPerson?: IPersonValue; TargetPersonId?: number; TargetAssetID?: number;
  AssignedDate: string; ReclaimedDate?: string; AllocationStatus: AllocationStatus; Notes?: string;
}
export type ILicenceAssignmentFormValues = Omit<ILicenceAssignment, 'Id' | 'TargetPerson'> & { TargetPersonEmail?: string };
