import { SharePointService } from './SharePointService';
import { IAccessRequest } from '../models/IAccessRequest';
export const ACCESS_REQUESTS_LIST: string = 'Access_Requests';
export class AccessRequestService {
  public static async getAll(): Promise<IAccessRequest[]> {
    return await SharePointService.getList(ACCESS_REQUESTS_LIST).items.select('Id','Title','UserEmail','RequestedRole','AccessStatus',
      'RequestedBy/Id','RequestedBy/Title','RequestedBy/EMail','ApprovedBy/Id','ApprovedBy/Title','ApprovedBy/EMail',
      'ProvisionedBy/Id','ProvisionedBy/Title','ProvisionedBy/EMail','RequestedOn','ApprovedOn','ProvisionedOn','Notes')
      .expand('RequestedBy','ApprovedBy','ProvisionedBy').top(5000).orderBy('Id', false).get();
  }
  public static async create(values: any): Promise<void> {
    const email: string = String(values.UserEmail || values.Title || '').trim().toLowerCase();
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) { throw new Error('Enter a valid work email address.'); }
    if (['Admin','Editor','Viewer'].indexOf(values.RequestedRole) < 0) { throw new Error('Select a valid requested role.'); }
    const duplicate: any[] = await SharePointService.getList(ACCESS_REQUESTS_LIST).items
      .filter("UserEmail eq '" + email.replace(/'/g,"''") + "' and AccessStatus eq 'Pending'").select('Id').top(1).get();
    if (duplicate.length) { throw new Error('This user already has a pending access request.'); }
    const payload: any = { Title: email, UserEmail: email, RequestedRole: values.RequestedRole, AccessStatus: 'Pending',
      RequestedOn: new Date().toISOString(), Notes: values.Notes || '' };
    if (values.RequestedByEmail) { payload.RequestedById = await SharePointService.ensureUser(values.RequestedByEmail); }
    await SharePointService.getList(ACCESS_REQUESTS_LIST).items.add(payload);
  }
  public static async update(id: number, values: any): Promise<void> {
    const current: any = await SharePointService.getList(ACCESS_REQUESTS_LIST).items.getById(id).select('Id','AccessStatus').get();
    const allowed: string[] = ['Pending','Approved','Active','Rejected','Revoked'];
    if (allowed.indexOf(values.AccessStatus) < 0) { throw new Error('Invalid access request status.'); }
    if (current.AccessStatus === 'Rejected' || current.AccessStatus === 'Revoked') { throw new Error('Rejected or revoked requests are closed and cannot be changed.'); }
    const payload: any = { AccessStatus: values.AccessStatus, Notes: values.Notes || '' };
    if (values.AccessStatus === 'Approved') { payload.ApprovedOn = new Date().toISOString(); if (values.ApprovedByEmail) payload.ApprovedById = await SharePointService.ensureUser(values.ApprovedByEmail); }
    if (values.AccessStatus === 'Active') { payload.ProvisionedOn = new Date().toISOString(); if (values.ProvisionedByEmail) payload.ProvisionedById = await SharePointService.ensureUser(values.ProvisionedByEmail); }
    // This updates the request record only. It does not grant SharePoint or Entra permissions.
    await SharePointService.getList(ACCESS_REQUESTS_LIST).items.getById(id).update(payload);
  }
}
