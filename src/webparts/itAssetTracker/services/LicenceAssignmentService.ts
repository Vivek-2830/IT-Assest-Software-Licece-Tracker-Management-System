import { SharePointService } from './SharePointService';
import { ILicenceAssignment } from '../models/ILicenceAssignment';
export const LICENCE_ASSIGNMENTS_LIST: string = 'Licence_Assignments';
const SEAT_MODELS: string[] = ['Named-user seat','Device seat','Concurrent seat'];
export class LicenceAssignmentService {
  public static async getAll(): Promise<ILicenceAssignment[]> {
    const rows: any[] = await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items
      .select('Id','Title','LicenceID/Id','LicenceCodeSnapshot','TargetPerson/Id','TargetPerson/Title','TargetPerson/EMail',
        'TargetAssetID','AssignedDate','ReclaimedDate','AllocationStatus','Notes')
      .expand('LicenceID','TargetPerson')
      .top(5000).orderBy('Id', false).get();
    // Flatten the SharePoint lookup object into its numeric parent item ID for the UI.
    return rows.map((row: any) => ({
      ...row,
      LicenceIDId: row.LicenceID ? row.LicenceID.Id : null,
      LicenceID: row.LicenceID ? row.LicenceID.Id : null
    })) as ILicenceAssignment[];
  }
  private static async validate(values: any, id?: number): Promise<any> {
    const licenceId: number = Number(values.LicenceID);
    if (!licenceId || !values.AssignedDate) { throw new Error('Licence and assignment date are required.'); }
    const licence: any = await SharePointService.getList('Software_Licences').items.getById(licenceId)
      .select('Id','Title','LicenceCode','LicenceModel','PurchasedSeats','LicenceStatus').get();
    if (licence.LicenceStatus !== 'Active') { throw new Error('Only Active licences can be allocated.'); }
    if (SEAT_MODELS.indexOf(licence.LicenceModel) < 0) { throw new Error('Allocations are only supported for named-user, device or concurrent seat licences.'); }
    if (licence.LicenceModel === 'Named-user seat' && !values.TargetPersonEmail) { throw new Error('Select a target person for a named-user licence.'); }
    if (licence.LicenceModel === 'Device seat' && !values.TargetAssetID) { throw new Error('Enter a target asset ID for a device licence.'); }
    const openRows: any[] = await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items
      .filter("LicenceIDId eq " + licenceId + " and AllocationStatus eq 'Open'").select('Id','TargetAssetID','TargetPerson/EMail').expand('TargetPerson').top(5000).get();
    const active: any[] = openRows.filter((r: any) => r.Id !== id);
    if (active.length >= Number(licence.PurchasedSeats || 0) && values.AllocationStatus !== 'Reclaimed') {
      throw new Error('No licence seats are available. Purchased seats: ' + Number(licence.PurchasedSeats || 0) + '.');
    }
    if (values.TargetPersonEmail && active.some((r: any) => r.TargetPerson && String(r.TargetPerson.EMail).toLowerCase() === String(values.TargetPersonEmail).toLowerCase())) {
      throw new Error('This person already has an active allocation for this licence.');
    }
    if (values.TargetAssetID && active.some((r: any) => Number(r.TargetAssetID) === Number(values.TargetAssetID))) {
      throw new Error('This asset already has an active allocation for this licence.');
    }
    return licence;
  }
  public static async create(values: any): Promise<void> {
    const licence: any = await this.validate(values);
    const payload: any = { Title: values.Title || licence.Title, LicenceIDId: Number(values.LicenceID), LicenceCodeSnapshot: licence.LicenceCode,
      TargetAssetID: values.TargetAssetID ? Number(values.TargetAssetID) : null,
      AssignedDate: new Date(values.AssignedDate).toISOString(), ReclaimedDate: null, AllocationStatus: 'Open', Notes: values.Notes || '' };
    if (values.TargetPersonEmail) { payload.TargetPersonId = await SharePointService.ensureUser(values.TargetPersonEmail); }
    await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items.add(payload);
  }
  public static async update(id: number, values: any): Promise<void> {
    const current: any = await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items.getById(id).select('Id','LicenceID/Id','AllocationStatus','AssignedDate').expand('LicenceID').get();
    const currentLicenceId: number = current.LicenceID ? Number(current.LicenceID.Id) : 0;
    if (!currentLicenceId) { throw new Error('The allocation does not have a valid Licence ID lookup.'); }
    if (current.AllocationStatus === 'Reclaimed') { throw new Error('Reclaimed allocations are historical records and cannot be reopened.'); }
    const isReclaim: boolean = values.AllocationStatus === 'Reclaimed' || !!values.ReclaimedDate;
    if (values.ReclaimedDate && new Date(values.ReclaimedDate) < new Date(current.AssignedDate)) { throw new Error('Reclaimed date cannot be earlier than assigned date.'); }
    const licence: any = await this.validate({ ...values, LicenceID: currentLicenceId, AllocationStatus: isReclaim ? 'Reclaimed' : 'Open' }, id);
    const payload: any = { Title: values.Title || licence.Title, LicenceIDId: currentLicenceId, LicenceCodeSnapshot: licence.LicenceCode,
      TargetAssetID: values.TargetAssetID ? Number(values.TargetAssetID) : null,
      AssignedDate: new Date(values.AssignedDate).toISOString(), AllocationStatus: isReclaim ? 'Reclaimed' : 'Open',
      ReclaimedDate: isReclaim ? (values.ReclaimedDate ? new Date(values.ReclaimedDate).toISOString() : new Date().toISOString()) : null,
      Notes: values.Notes || '' };
    payload.TargetPersonId = values.TargetPersonEmail ? await SharePointService.ensureUser(values.TargetPersonEmail) : null;
    await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items.getById(id).update(payload);
  }
}
