// import { SharePointService } from './SharePointService';
// import { IAccessRequest } from '../models/IAccessRequest';

// export const ACCESS_REQUESTS_LIST: string = 'Access_Requests';

// // These are the SharePoint INTERNAL column names. The columns are Person or Group fields.
// const REQUESTED_BY_FIELD: string = 'RequestedBy';
// const APPROVED_BY_FIELD: string = 'ApprovedBy';
// const PROVISIONED_BY_FIELD: string = 'ProvisionedBy';

// export class AccessRequestService {
//   public static async getAll(): Promise<IAccessRequest[]> {
//     return await SharePointService.getList(ACCESS_REQUESTS_LIST).items
//       .select(
//         'Id', 'Title', 'UserEmail', 'RequestedRole', 'AccessStatus',
//         REQUESTED_BY_FIELD + '/Id', REQUESTED_BY_FIELD + '/Title', REQUESTED_BY_FIELD + '/EMail',
//         APPROVED_BY_FIELD + '/Id', APPROVED_BY_FIELD + '/Title', APPROVED_BY_FIELD + '/EMail',
//         PROVISIONED_BY_FIELD + '/Id', PROVISIONED_BY_FIELD + '/Title', PROVISIONED_BY_FIELD + '/EMail',
//         'RequestedOn', 'ApprovedOn', 'ProvisionedOn', 'Notes'
//       )
//       .expand(REQUESTED_BY_FIELD, APPROVED_BY_FIELD, PROVISIONED_BY_FIELD)
//       .top(5000)
//       .orderBy('Id', false)
//       .get();
//   }

//   public static async create(values: any): Promise<void> {
//     const email: string = String(values.UserEmail || '').trim().toLowerCase();
//     if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
//       throw new Error('Enter a valid email address for User Email.');
//     }
//     if (['Admin', 'Editor', 'Viewer'].indexOf(values.RequestedRole) < 0) {
//       throw new Error('Select a valid Requested Role.');
//     }

//     const duplicate: any[] = await SharePointService.getList(ACCESS_REQUESTS_LIST).items
//       .filter("UserEmail eq '" + email.replace(/'/g, "''") + "' and AccessStatus eq 'Pending'")
//       .select('Id').top(1).get();
//     if (duplicate.length > 0) {
//       throw new Error('This user already has a pending access request.');
//     }

//     const payload: any = {
//       Title: email,
//       UserEmail: email,
//       RequestedRole: values.RequestedRole,
//       AccessStatus: 'Pending',
//       RequestedOn: new Date().toISOString(),
//       Notes: values.Notes || ''
//     };

//     if (values.RequestedByEmail) {
//       payload[REQUESTED_BY_FIELD + 'Id'] = await SharePointService.ensureUser(values.RequestedByEmail);
//     }

//     await SharePointService.getList(ACCESS_REQUESTS_LIST).items.add(payload);
//   }

//   public static async update(id: number, values: any): Promise<void> {
//     const list: any = SharePointService.getList(ACCESS_REQUESTS_LIST);
//     const current: any = await list.items.getById(id).select('Id', 'AccessStatus').get();
//     const allowed: string[] = ['Pending', 'Approved', 'Active', 'Rejected', 'Revoked'];

//     if (allowed.indexOf(values.AccessStatus) < 0) {
//       throw new Error('Select a valid Access Status.');
//     }
//     if (current.AccessStatus === 'Rejected' || current.AccessStatus === 'Revoked') {
//       throw new Error('Rejected or revoked requests are closed and cannot be changed.');
//     }

//     const payload: any = {
//       AccessStatus: values.AccessStatus,
//       Notes: values.Notes || ''
//     };

//     // Save selected users into SharePoint Person or Group columns.
//     if (values.RequestedByEmail) {
//       payload[REQUESTED_BY_FIELD + 'Id'] = await SharePointService.ensureUser(values.RequestedByEmail);
//     }
//     if (values.ApprovedByEmail) {
//       payload[APPROVED_BY_FIELD + 'Id'] = await SharePointService.ensureUser(values.ApprovedByEmail);
//     }
//     if (values.ProvisionedByEmail) {
//       payload[PROVISIONED_BY_FIELD + 'Id'] = await SharePointService.ensureUser(values.ProvisionedByEmail);
//     }

//     // Set dates only when the request first enters the relevant status.
//     if (values.AccessStatus === 'Approved' && current.AccessStatus !== 'Approved') {
//       payload.ApprovedOn = new Date().toISOString();
//     }
//     if (values.AccessStatus === 'Active' && current.AccessStatus !== 'Active') {
//       payload.ProvisionedOn = new Date().toISOString();
//     }

//     await list.items.getById(id).update(payload);
//   }
// }
