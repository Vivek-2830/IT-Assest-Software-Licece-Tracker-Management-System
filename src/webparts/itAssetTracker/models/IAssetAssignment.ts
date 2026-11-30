export type AssignmentStatus = 'Open' | 'Closed';
export type AssetCondition = 'Good' | 'Fair' | 'Damaged' | 'Unknown';

export interface IPersonValue {
  Id?: number;
  Title?: string;
  EMail?: string;
  Email?: string;
}

export interface IAssetAssignment {
  Id: number;
  Title: string;
  AssetID: number;
  AssetIDId?: number;
  AssetTag?: string;
  AssetTagSnapshot: string;
  AssignedTo?: IPersonValue;
  AssignedToId?: number;
  AssignedBy?: IPersonValue;
  AssignedById?: number;
  ReceivedBy?: IPersonValue;
  ReceivedById?: number;
  AssignedDate: string;
  ReturnedDate?: string;
  ConditionOut?: AssetCondition;
  ConditionIn?: AssetCondition;
  AssignmentStatus: AssignmentStatus;
  Notes?: string;
}

export interface IAssetAssignmentFormValues {
  Title?: string;
  AssetID: number | '';
  AssignedToEmail: string;
  AssignedByEmail: string;
  ReceivedByEmail: string;
  AssignedDate: string;
  ReturnedDate: string;
  ConditionOut: string;
  ConditionIn: string;
  AssignmentStatus: AssignmentStatus;
  Notes: string;
}
