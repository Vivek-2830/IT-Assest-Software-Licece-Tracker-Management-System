import { SharePointService } from './SharePointService';
import { ISoftwareLicence } from '../models/ISoftwareLicence';
export const SOFTWARE_LICENCES_LIST: string = 'Software_Licences';
export class SoftwareLicenceService {
  public static async getAll(): Promise<ISoftwareLicence[]> {
    return await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.top(5000).orderBy('Id', false).get();
  }
  private static async activeAllocations(licenceId: number): Promise<number> {
    const rows: any[] = await SharePointService.getList('Licence_Assignments').items
      .filter("LicenceID eq " + licenceId + " and AllocationStatus eq 'Open'").select('Id').top(5000).get();
    return rows.length;
  }
  private static async validate(values: any, id?: number): Promise<void> {
    if (!values.Title || !values.LicenceCode || !values.Vendor) { throw new Error('Software name, licence code and vendor are required.'); }
    const code: string = String(values.LicenceCode).replace(/'/g, "''");
    const rows: any[] = await SharePointService.getList(SOFTWARE_LICENCES_LIST).items
      .filter("LicenceCode eq '" + code + "'").select('Id').top(5).get();
    if (rows.some((r: any) => r.Id !== id)) { throw new Error('Licence code must be unique.'); }
    const seats: number = Number(values.PurchasedSeats || 0);
    if (seats < 0) { throw new Error('Purchased seats cannot be negative.'); }
    if (id) {
      const allocated: number = await this.activeAllocations(id);
      if (values.PurchasedSeats !== '' && values.PurchasedSeats !== undefined && seats < allocated) {
        throw new Error('Purchased seats cannot be lower than active allocations (' + allocated + ').');
      }
      if ((values.LicenceStatus === 'Cancelled' || values.LicenceStatus === 'Expired' || values.LicenceStatus === 'Archived') && allocated > 0) {
        throw new Error('Reclaim all active allocations before cancelling, expiring or archiving this licence.');
      }
    }
  }
  private static payload(v: any): any {
    return { Title: String(v.Title || '').trim(), LicenceCode: String(v.LicenceCode || '').trim(), Vendor: v.Vendor || '',
      LicenceModel: v.LicenceModel || '', PurchasedSeats: v.PurchasedSeats === '' || v.PurchasedSeats === undefined ? null : Number(v.PurchasedSeats),
      StartDate: v.StartDate ? new Date(v.StartDate).toISOString() : null, RenewalDate: v.RenewalDate ? new Date(v.RenewalDate).toISOString() : null,
      Renewable: !!v.Renewable, AutoRenew: !!v.AutoRenew, BillingFrequency: v.BillingFrequency || '',
      Amount: v.Amount === '' || v.Amount === undefined ? null : Number(v.Amount), CurrencyCode: v.CurrencyCode || 'GBP',
      LicenceStatus: v.LicenceStatus || 'Active', VendorContact: v.VendorContact || '', ContractReference: v.ContractReference || '', Notes: v.Notes || '' };
  }
  public static async create(values: any): Promise<void> { await this.validate(values); await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.add(this.payload(values)); }
  public static async update(id: number, values: any): Promise<void> { await this.validate(values, id); await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.getById(id).update(this.payload(values)); }
  public static async getById(id: number): Promise<ISoftwareLicence> { return await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.getById(id).get(); }
}
