export type LicenceModel = 'Named-user seat' | 'Device seat' | 'Concurrent seat' | 'Site/Unlimited' | 'Non-seat' | 'Perpetual';
export type LicenceStatus = 'Active' | 'Cancelled' | 'Expired' | 'Archived';
export interface ISoftwareLicence {
  Id: number; Title: string; LicenceCode: string; Vendor: string; LicenceModel?: LicenceModel;
  PurchasedSeats?: number; AvailableSeats?: number; StartDate?: string; RenewalDate?: string; Renewable?: boolean;
  AutoRenew?: boolean; BillingFrequency?: 'Monthly' | 'Quarterly' | 'Yearly' | 'One-time' | 'Other';
  Amount?: number; CurrencyCode?: string; LicenceStatus: LicenceStatus; VendorContact?: string;
  ContractReference?: string; Notes?: string; LastRenewedOn?: string;
}
export type ISoftwareLicenceFormValues = Omit<ISoftwareLicence, 'Id'>;
