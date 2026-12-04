import { SharePointService } from './SharePointService';
import { ISoftwareLicence } from '../models/ISoftwareLicence';

export const SOFTWARE_LICENCES_LIST: string = 'Software_Licences';

export class SoftwareLicenceService {
  /**
   * Counts open licence allocation records and persists the remaining seats.
   * Assumption: each Open Licence_Assignments row represents one assigned seat.
   */
  public static async syncAvailableSeats(licenceId: number, purchasedSeats?: number): Promise<number> {
    const licence: any = await SharePointService.getList(SOFTWARE_LICENCES_LIST).items
      .getById(licenceId).select('Id', 'PurchasedSeats', 'AvailableSeats').get();
    const purchased: number = purchasedSeats === undefined || purchasedSeats === null
      ? Number(licence.PurchasedSeats || 0) : Number(purchasedSeats || 0);

    const rows: any[] = await SharePointService.getList('Licence_Assignments').items
      .filter("LicenceID eq " + licenceId + " and AllocationStatus eq 'Open'")
      .select('Id').top(5000).get();

    const available: number = Math.max(0, purchased - rows.length);
    if (Number(licence.AvailableSeats) !== available) {
      await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.getById(licenceId)
        .update({ AvailableSeats: available });
    }
    return available;
  }

  public static async getAll(): Promise<ISoftwareLicence[]> {
    const rows: any[] = await SharePointService.getList(SOFTWARE_LICENCES_LIST).items
      .top(5000).orderBy('Id', false).get();

    // Recalculate and persist AvailableSeats whenever the Software Licences screen loads.
    return await Promise.all(rows.map(async (row: any) => ({
      ...row,
      AvailableSeats: await this.syncAvailableSeats(Number(row.Id), Number(row.PurchasedSeats || 0))
    }))) as ISoftwareLicence[];
  }

  private static async activeAllocations(licenceId: number): Promise<number> {
    const rows: any[] = await SharePointService.getList('Licence_Assignments').items
      .filter("LicenceID eq " + licenceId + " and AllocationStatus eq 'Open'")
      .select('Id').top(5000).get();
    return rows.length;
  }

  private static async validate(values: any, id?: number): Promise<void> {
    if (!values.Title || !values.LicenceCode || !values.Vendor) {
      throw new Error('Software name, licence code and vendor are required.');
    }
    const code: string = String(values.LicenceCode).replace(/'/g, "''");
    const rows: any[] = await SharePointService.getList(SOFTWARE_LICENCES_LIST).items
      .filter("LicenceCode eq '" + code + "'").select('Id').top(5).get();
    if (rows.some((r: any) => r.Id !== id)) {
      throw new Error('Licence code must be unique.');
    }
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
    const purchased: number = v.PurchasedSeats === '' || v.PurchasedSeats === undefined || v.PurchasedSeats === null
      ? 0 : Number(v.PurchasedSeats);
    const available: number = v.AvailableSeats === '' || v.AvailableSeats === undefined || v.AvailableSeats === null
      ? purchased : Number(v.AvailableSeats);
    return {
      Title: String(v.Title || '').trim(),
      LicenceCode: String(v.LicenceCode || '').trim(),
      Vendor: v.Vendor || '',
      LicenceModel: v.LicenceModel || '',
      PurchasedSeats: v.PurchasedSeats === '' || v.PurchasedSeats === undefined ? null : purchased,
      AvailableSeats: available,
      StartDate: v.StartDate ? new Date(v.StartDate).toISOString() : null,
      RenewalDate: v.RenewalDate ? new Date(v.RenewalDate).toISOString() : null,
      Renewable: !!v.Renewable,
      AutoRenew: !!v.AutoRenew,
      BillingFrequency: v.BillingFrequency || '',
      Amount: v.Amount === '' || v.Amount === undefined ? null : Number(v.Amount),
      CurrencyCode: v.CurrencyCode || 'GBP',
      LicenceStatus: v.LicenceStatus || 'Active',
      VendorContact: v.VendorContact || '',
      ContractReference: v.ContractReference || '',
      Notes: v.Notes || ''
    };
  }

  public static async create(values: any): Promise<void> {
    await this.validate(values);
    const result: any = await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.add(this.payload(values));
    if (result && result.data && result.data.Id) {
      await this.syncAvailableSeats(Number(result.data.Id), Number(values.PurchasedSeats || 0));
    }
  }

  public static async update(id: number, values: any): Promise<void> {
    await this.validate(values, id);
    const payload: any = this.payload(values);
    // Do not trust a manually entered Available Seats value; derive it from active allocations.
    const allocated: number = await this.activeAllocations(id);
    payload.AvailableSeats = Math.max(0, Number(payload.PurchasedSeats || 0) - allocated);
    await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.getById(id).update(payload);
  }

  public static async delete(id: number): Promise<void> {
    const allocated: number = await this.activeAllocations(id);
    if (allocated > 0) {
      throw new Error('This licence cannot be deleted while it has ' + allocated + ' open allocation(s). Reclaim the allocations first.');
    }
    await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.getById(id).delete();
  }

  public static async getById(id: number): Promise<ISoftwareLicence> {
    return await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.getById(id).get();
  }
}
