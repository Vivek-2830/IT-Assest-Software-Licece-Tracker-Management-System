import { IPersonValue } from './IAssetAssignment';
export type RequestedRole = 'Admin' | 'Editor' | 'Viewer';
export type AccessStatus = 'Pending' | 'Approved' | 'Active' | 'Rejected' | 'Revoked';
export interface IAccessRequest {
  Id: number; Title: string; UserEmail: string; RequestedRole: RequestedRole; AccessStatus: AccessStatus;
  RequestedBy?: IPersonValue; ApprovedBy?: IPersonValue; ProvisionedBy?: IPersonValue;
  RequestedOn?: string; ApprovedOn?: string; ProvisionedOn?: string; Notes?: string;
}
export type IAccessRequestFormValues = Omit<IAccessRequest, 'Id' | 'RequestedBy' | 'ApprovedBy' | 'ProvisionedBy'> & {
  RequestedByEmail?: string; ApprovedByEmail?: string; ProvisionedByEmail?: string;
};
