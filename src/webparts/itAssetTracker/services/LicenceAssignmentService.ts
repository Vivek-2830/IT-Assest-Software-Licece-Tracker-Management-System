import { SharePointService } from './SharePointService';
import { ILicenceAssignment, ILicenceLookupOption } from '../models/ILicenceAssignment';

export const LICENCE_ASSIGNMENTS_LIST: string = 'Licence_Assignments';
export const SOFTWARE_LICENCES_LIST: string = 'Software_Licences';
const SEAT_MODELS: string[] = ['Named-user seat', 'Device seat', 'Concurrent seat'];

interface ITargetAssetField { internalName: string; typeAsString: string; }

// Resolve the actual SharePoint internal name at runtime. SharePoint may create
// an encoded internal name when the column was originally created with spaces.

export class LicenceAssignmentService {
  private static targetAssetFieldCache: ITargetAssetField | null = null;
  private static licenceCodeSnapshotFieldCache: string | null = null;

  private static async getLicenceCodeSnapshotField(): Promise<string> {
    if (this.licenceCodeSnapshotFieldCache) { return this.licenceCodeSnapshotFieldCache; }
    const fields: any[] = await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).fields.get();
    const normalize: (value: any) => string = (value: any): string =>
      String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
    const field: any = fields.filter((f: any) =>
      normalize(f.Title) === 'licencecodesnapshot' ||
      normalize(f.InternalName) === 'licencecodesnapshot' ||
      normalize(f.InternalName) === 'licence_x0020_code_x0020_snapshot'
    )[0];
    if (!field) {
      throw new Error('Licence Code Snapshot column was not found in Licence_Assignments. Add a Single line of text column with display name "Licence Code Snapshot".');
    }
    this.licenceCodeSnapshotFieldCache = String(field.InternalName);
    return this.licenceCodeSnapshotFieldCache;
  }

  private static async getTargetAssetField(): Promise<ITargetAssetField> {
    if (this.targetAssetFieldCache) { return this.targetAssetFieldCache; }

    const list: any = SharePointService.getList(LICENCE_ASSIGNMENTS_LIST);
    // PnPjs 2.x fields extension is registered in ItAssetTrackerWebPart.ts.
    const fields: any[] = await list.fields.get();

    // Match display names and internal names. SharePoint internal names are
    // permanent after column creation and may contain historical spelling
    // mistakes (the existing list has TargetAssestID).
    const normalize: (value: any) => string = (value: any): string =>
      String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');

    const acceptedNames: string[] = [
      'targetassetid',
      'targetassestid', // Existing SharePoint internal name (spelling typo)
      'targetassetid'
    ];

    const candidates: any[] = fields.filter((f: any) => {
      const internalName: string = normalize(f.InternalName);
      const title: string = normalize(f.Title);
      return acceptedNames.indexOf(internalName) >= 0 ||
        acceptedNames.indexOf(title) >= 0;
    });

    // Prefer an actual Number/Lookup field if duplicate display-name matches exist.
    const field: any = candidates.filter((f: any) =>
      f.TypeAsString === 'Number' || f.TypeAsString === 'Lookup'
    )[0] || candidates[0];

    if (!field) {
      const found: string[] = fields
        .filter((f: any) => /asset/i.test(String(f.Title || '') + ' ' + String(f.InternalName || '')))
        .map((f: any) => String(f.Title || f.InternalName) + ' [' + String(f.InternalName || '') + ']');
      throw new Error(
        'Target Asset ID column could not be resolved in Licence_Assignments. ' +
        'Expected a Number or single-value Lookup column. Asset-related columns found: ' +
        (found.length ? found.join(', ') : 'none') + '.'
      );
    }

    const typeAsString: string = String(field.TypeAsString || '');
    if (typeAsString !== 'Number' && typeAsString !== 'Lookup') {
      throw new Error(
        'The matched Target Asset ID field "' + String(field.Title || field.InternalName) +
        '" must be a Number or single-value Lookup column. Current SharePoint type: ' + typeAsString
      );
    }

    this.targetAssetFieldCache = {
      internalName: String(field.InternalName),
      typeAsString: typeAsString
    };
    return this.targetAssetFieldCache;
  }

  private static async getTargetAssetSelect(): Promise<{ select: string; expand: string[] }> {
    const field: ITargetAssetField = await this.getTargetAssetField();
    if (field.typeAsString === 'Lookup') {
      return { select: field.internalName + '/Id', expand: [field.internalName] };
    }
    return { select: field.internalName, expand: [] };
  }

  private static readTargetAssetId(row: any, field: ITargetAssetField): number | string {
    const value: any = row[field.internalName];
    if (field.typeAsString === 'Lookup' || field.typeAsString === 'LookupMulti') {
      return value && value.Id ? Number(value.Id) : '';
    }
    return value === null || value === undefined ? '' : value;
  }

  public static async getLicenceOptions(): Promise<ILicenceLookupOption[]> {
    const rows: any[] = await SharePointService.getList(SOFTWARE_LICENCES_LIST).items
      .select('Id', 'Title', 'LicenceCode', 'LicenceModel', 'LicenceStatus', 'PurchasedSeats')
      .top(5000).orderBy('Id', false).get();
    return rows.map((r: any) => ({
      Id: Number(r.Id), Title: r.Title || '',
      LicenceModel: r.LicenceModel || '', LicenceCode: r.LicenceCode || '', LicenceStatus: r.LicenceStatus || '',
      PurchasedSeats: Number(r.PurchasedSeats || 0)
    }));
  }

  public static async getAll(): Promise<ILicenceAssignment[]> {
    const target: ITargetAssetField = await this.getTargetAssetField();
    const targetQuery = await this.getTargetAssetSelect();
    const snapshotField: string = await this.getLicenceCodeSnapshotField();
    const selectFields: string[] = [
      'Id', 'Title', 'LicenceID/Id',
      'TargetPerson/Id', 'TargetPerson/Title', 'TargetPerson/EMail',
      targetQuery.select, snapshotField, 'AssignedDate', 'ReclaimedDate', 'AllocationStatus', 'Notes'
    ];
    const expandFields: string[] = ['LicenceID', 'TargetPerson'].concat(targetQuery.expand);
    const assignmentItems: any = SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items;
    let assignmentQuery: any = assignmentItems.select.apply(assignmentItems, selectFields);
    assignmentQuery = assignmentQuery.expand.apply(assignmentQuery, expandFields);
    const rows: any[] = await assignmentQuery.top(5000).orderBy('Id', false).get();
    return rows.map((row: any) => ({
      ...row,
      LicenceIDId: row.LicenceID ? Number(row.LicenceID.Id) : null,
      LicenceID: row.LicenceID ? Number(row.LicenceID.Id) : null,
      TargetAssetID: this.readTargetAssetId(row, target),
      LicenceCodeSnapshot: row[snapshotField] || ''
    })) as ILicenceAssignment[];
  }

  private static async validate(values: any, id?: number): Promise<any> {
    const licenceId: number = Number(values.LicenceID);
    if (!licenceId || !values.AssignedDate) { throw new Error('Licence and assignment date are required.'); }
    const licence: any = await SharePointService.getList(SOFTWARE_LICENCES_LIST).items.getById(licenceId)
      .select('Id', 'Title', 'LicenceModel', 'PurchasedSeats', 'LicenceStatus').get();
    if (licence.LicenceStatus !== 'Active') { throw new Error('Only Active licences can be allocated.'); }
    if (SEAT_MODELS.indexOf(licence.LicenceModel) < 0) { throw new Error('Allocations are only supported for named-user, device or concurrent seat licences.'); }
    if (licence.LicenceModel === 'Named-user seat' && !values.TargetPersonEmail) { throw new Error('Select a target person for a named-user licence.'); }
    if (licence.LicenceModel === 'Device seat' && !values.TargetAssetID) { throw new Error('Enter a Target Asset ID for a device licence.'); }

    const target: ITargetAssetField = await this.getTargetAssetField();
    const targetIdField: string = (target.typeAsString === 'Lookup') ? target.internalName + 'Id' : target.internalName;
    const targetSelect: string = (target.typeAsString === 'Lookup') ? target.internalName + '/Id' : target.internalName;
    const targetExpand: string[] = (target.typeAsString === 'Lookup') ? [target.internalName] : [];
    let query: any = SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items
      .filter("LicenceIDId eq " + licenceId + " and AllocationStatus eq 'Open'")
      .select('Id', 'TargetPerson/EMail', targetSelect)
      .top(5000);
    if (targetExpand.length) { query = query.expand.apply(query, ['TargetPerson'].concat(targetExpand)); }
    else { query = query.expand('TargetPerson'); }
    const openRows: any[] = await query.get();
    const active: any[] = openRows.filter((r: any) => r.Id !== id);
    if (active.length >= Number(licence.PurchasedSeats || 0) && values.AllocationStatus !== 'Reclaimed') {
      throw new Error('No licence seats are available. Purchased seats: ' + Number(licence.PurchasedSeats || 0) + '.');
    }
    if (values.TargetPersonEmail && active.some((r: any) => r.TargetPerson && String(r.TargetPerson.EMail).toLowerCase() === String(values.TargetPersonEmail).toLowerCase())) {
      throw new Error('This person already has an active allocation for this licence.');
    }
    if (values.TargetAssetID && active.some((r: any) => {
      const targetValue: any = r[target.internalName];
      const existingId: any = (target.typeAsString === 'Lookup') ? (targetValue && targetValue.Id) : targetValue;
      return Number(existingId) === Number(values.TargetAssetID);
    })) { throw new Error('This asset already has an active allocation for this licence.'); }
    return licence;
  }

  private static async buildPayload(values: any, licence: any, isReclaim: boolean): Promise<any> {
    const target: ITargetAssetField = await this.getTargetAssetField();
    const isLookup: boolean = target.typeAsString === 'Lookup';
    const snapshotField: string = await this.getLicenceCodeSnapshotField();
    const payload: any = {
      Title: values.Title || licence.Title,
      LicenceIDId: Number(values.LicenceID),
            AssignedDate: new Date(values.AssignedDate).toISOString(),
      AllocationStatus: isReclaim ? 'Reclaimed' : 'Open',
      ReclaimedDate: isReclaim ? (values.ReclaimedDate ? new Date(values.ReclaimedDate).toISOString() : new Date().toISOString()) : null,
      Notes: values.Notes || ''
    };
    payload[snapshotField] = String(licence.LicenceCode || values.LicenceCodeSnapshot || '');
    payload[isLookup ? target.internalName + 'Id' : target.internalName] = values.TargetAssetID ? Number(values.TargetAssetID) : null;
    payload.TargetPersonId = values.TargetPersonEmail ? await SharePointService.ensureUser(values.TargetPersonEmail) : null;
    return payload;
  }

  public static async create(values: any): Promise<void> {
    const licence: any = await this.validate(values);
    const payload: any = await this.buildPayload(values, licence, false);
    await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items.add(payload);
  }

  public static async update(id: number, values: any): Promise<void> {
    const current: any = await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items.getById(id)
      .select('Id', 'LicenceID/Id', 'AllocationStatus', 'AssignedDate').expand('LicenceID').get();
    const currentLicenceId: number = current.LicenceID ? Number(current.LicenceID.Id) : 0;
    if (!currentLicenceId) { throw new Error('The allocation does not have a valid Licence ID lookup.'); }
    if (current.AllocationStatus === 'Reclaimed') { throw new Error('Reclaimed allocations are historical records and cannot be reopened.'); }
    const isReclaim: boolean = values.AllocationStatus === 'Reclaimed' || !!values.ReclaimedDate;
    if (values.ReclaimedDate && new Date(values.ReclaimedDate) < new Date(current.AssignedDate)) { throw new Error('Reclaimed date cannot be earlier than assigned date.'); }
    const valuesToValidate: any = { ...values, LicenceID: currentLicenceId, AllocationStatus: isReclaim ? 'Reclaimed' : 'Open' };
    const licence: any = await this.validate(valuesToValidate, id);
    const payload: any = await this.buildPayload(valuesToValidate, licence, isReclaim);
    payload.LicenceIDId = currentLicenceId;
    await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items.getById(id).update(payload);
  }

  public static async delete(id: number): Promise<void> {
    if (!id || id <= 0) { throw new Error('A valid Licence Assignment ID is required.'); }
    await SharePointService.getList(LICENCE_ASSIGNMENTS_LIST).items.getById(id).delete();
  }
}

