import { IPersonValue } from './IAssetAssignment';

export type AllocationStatus = 'Open' | 'Reclaimed';

export interface ILicenceAssignment {
  Id: number;
  Title: string;
  LicenceID: number;
  LicenceIDId?: number;
  TargetPerson?: IPersonValue;
  TargetPersonId?: number;
  TargetAssetID?: number | string;
  LicenceCodeSnapshot?: string;
  AssignedDate: string;
  ReclaimedDate?: string;
  AllocationStatus: AllocationStatus;
  Notes?: string;
}

export interface ILicenceLookupOption {
  Id: number;
  Title: string;
  LicenceModel: string;
  LicenceCode: string;
  LicenceStatus: string;
  PurchasedSeats: number;
}

export interface ILicenceAssignmentFormValues {
  Title: string;
  LicenceID: number | '';
  TargetPersonEmail: string;
  TargetAssetID: string;
  LicenceCodeSnapshot: string;
  AssignedDate: string;
  ReclaimedDate: string;
  AllocationStatus: AllocationStatus;
  Notes: string;
}
