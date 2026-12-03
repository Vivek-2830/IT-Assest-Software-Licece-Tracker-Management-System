import { SharePointService } from './SharePointService';
import { IAssetAssignment } from '../models/IAssetAssignment';

export const ASSET_ASSIGNMENTS_LIST: string = 'Asset_Assignments';

export interface IAssetLookupOption {
  Id: number;
  AssetTag: string;
  Title: string;
  AssetStatus: string;
  ArchivedOn?: string;
}

export class AssetAssignmentService {
  private static toSharePointDate(value: string): string | null {
    if (!value) { return null; }
    const date: Date = new Date(value);
    if (isNaN(date.getTime())) {
      throw new Error('Please enter a valid date.');
    }
    return date.toISOString();
  }

  private static async getOptionalUserId(email: string): Promise<number | null> {
    if (!email || !email.trim()) { return null; }
    return SharePointService.ensureUser(email.trim());
  }

  /** Fetch assets; the UI filters to Available for new assignments and retains the current asset during editing. */
  public static async getAssetLookupOptions(): Promise<IAssetLookupOption[]> {
    const rows: any[] = await SharePointService.getList('IT_Assets').items
      .select('Id', 'Title', 'AssetTag', 'AssetStatus', 'ArchivedOn')
      .top(5000).orderBy('AssetTag', true).get();

    return rows.map((row: any) => ({
      Id: Number(row.Id),
      AssetTag: row.AssetTag || ('Asset #' + row.Id),
      Title: row.Title || '',
      AssetStatus: row.AssetStatus || 'Unknown',
      ArchivedOn: row.ArchivedOn || ''
    })) as IAssetLookupOption[];
  }

  public static async getAll(): Promise<IAssetAssignment[]> {
    const list: any = SharePointService.getList(ASSET_ASSIGNMENTS_LIST);
    const rows: any[] = await list.items
      .select(
        'Id', 'Title',
        'AssetID/Id', 'AssetID/AssetTag', 'AssetTagSnapshot',
        'AssignedTo/Id', 'AssignedTo/Title', 'AssignedTo/EMail',
        'AssignedBy/Id', 'AssignedBy/Title', 'AssignedBy/EMail',
        'ReceivedBy/Id', 'ReceivedBy/Title', 'ReceivedBy/EMail',
        'AssignedDate', 'ReturnedDate', 'ConditionOut', 'ConditionIn',
        'AssignmentStatus', 'Notes'
      )
      .expand('AssetID', 'AssignedTo', 'AssignedBy', 'ReceivedBy')
      .top(5000).orderBy('Id', false).get();

    return rows.map((row: any) => ({
      ...row,
      AssetIDId: row.AssetID ? row.AssetID.Id : null,
      AssetTag: row.AssetID ? row.AssetID.AssetTag : row.AssetTagSnapshot,
      AssetID: row.AssetID ? row.AssetID.Id : null
    })) as IAssetAssignment[];
  }

  public static async create(values: any): Promise<void> {
    const assetId: number = Number(values.AssetID);
    if (!assetId || !values.AssignedToEmail || !values.AssignedDate) {
      throw new Error('Asset, Assigned To and Assigned Date are required.');
    }

    const asset: any = await SharePointService.getList('IT_Assets').items
      .getById(assetId)
      .select('Id', 'Title', 'AssetTag', 'AssetStatus', 'ArchivedOn').get();

    if (asset.ArchivedOn) { throw new Error('Archived assets cannot be assigned.'); }
    if (asset.AssetStatus !== 'Available') { throw new Error('Only Available assets can be assigned.'); }

    const existing: any[] = await SharePointService.getList(ASSET_ASSIGNMENTS_LIST).items
      .filter("AssetIDId eq " + assetId + " and AssignmentStatus eq 'Assigned'")
      .select('Id').top(1).get();

    if (existing.length) { throw new Error('This asset already has an Assigned assignment.'); }

    const assignedToId: number = await SharePointService.ensureUser(values.AssignedToEmail);
    const assignedById: number | null = await this.getOptionalUserId(values.AssignedByEmail);
    const receivedById: number | null = await this.getOptionalUserId(values.ReceivedByEmail);

    const payload: any = {
      Title: values.Title || ('Assignment - ' + asset.AssetTag),
      AssetIDId: assetId,
      AssetTagSnapshot: asset.AssetTag,
      AssignedToId: assignedToId,
      AssignedById: assignedById,
      ReceivedById: receivedById,
      AssignedDate: this.toSharePointDate(values.AssignedDate),
      ReturnedDate: this.toSharePointDate(values.ReturnedDate),
      ConditionOut: values.ConditionOut || null,
      ConditionIn: values.ConditionIn || null,
      AssignmentStatus: values.AssignmentStatus || 'Assigned',
      Notes: values.Notes || ''
    };

    if (payload.ReturnedDate && new Date(payload.ReturnedDate) < new Date(payload.AssignedDate)) {
      throw new Error('Returned date cannot be earlier than assigned date.');
    }

    const created: any = await SharePointService.getList(ASSET_ASSIGNMENTS_LIST).items.add(payload);

    if (payload.AssignmentStatus === 'Assigned') {
      await SharePointService.getList('IT_Assets').items.getById(assetId).update({
        AssetStatus: 'Assigned',
        CurrentHolderId: assignedToId,
        CurrentAssignmentID: created.data.Id
      });
    }
  }

  public static async update(id: number, values: any): Promise<void> {
    const list: any = SharePointService.getList(ASSET_ASSIGNMENTS_LIST);
    const current: any = await list.items.getById(id)
      .select('Id', 'AssetID/Id', 'AssignmentStatus', 'AssignedDate')
      .expand('AssetID').get();

    const currentAssetId: number = current.AssetID ? Number(current.AssetID.Id) : 0;
    if (!currentAssetId) { throw new Error('The assignment does not have a valid Asset ID lookup.'); }
    if (current.AssignmentStatus === 'Closed') {
      throw new Error('Closed assignments are historical records and cannot be edited.');
    }

    const assignedDate: string = this.toSharePointDate(values.AssignedDate);
    const returnedDate: string | null = this.toSharePointDate(values.ReturnedDate);

    if (returnedDate && assignedDate && new Date(returnedDate) < new Date(assignedDate)) {
      throw new Error('Returned date cannot be earlier than assigned date.');
    }

    const assignedToId: number | null = await this.getOptionalUserId(values.AssignedToEmail);
    const assignedById: number | null = await this.getOptionalUserId(values.AssignedByEmail);
    const receivedById: number | null = await this.getOptionalUserId(values.ReceivedByEmail);

    const isReturned: boolean = values.AssignmentStatus === 'Closed' || !!returnedDate;
    const finalReturnedDate: string | null = isReturned
      ? (returnedDate || new Date().toISOString())
      : null;

    const payload: any = {
      Title: values.Title || '',
      AssignedDate: assignedDate,
      ReturnedDate: finalReturnedDate,
      ConditionOut: values.ConditionOut || null,
      ConditionIn: values.ConditionIn || null,
      AssignmentStatus: isReturned ? 'Closed' : 'Assigned',
      Notes: values.Notes || '',
      AssignedToId: assignedToId,
      AssignedById: assignedById,
      ReceivedById: receivedById
    };

    await list.items.getById(id).update(payload);

    if (!isReturned && assignedToId) {
      await SharePointService.getList('IT_Assets').items.getById(currentAssetId)
        .update({
          AssetStatus: 'Assigned',
          CurrentHolderId: assignedToId,
          CurrentAssignmentID: id
        });
    }

    if (isReturned) {
      const asset: any = await SharePointService.getList('IT_Assets').items
        .getById(currentAssetId).select('CurrentAssignmentID').get();

      if (Number(asset.CurrentAssignmentID) === id) {
        await SharePointService.getList('IT_Assets').items.getById(currentAssetId).update({
          AssetStatus: 'Available',
          CurrentHolderId: null,
          CurrentAssignmentID: null
        });
      }
    }
  }

  /** Delete an assignment record and release its asset if this is still its current assignment. */
  public static async delete(id: number): Promise<void> {
    const assignment: any = await SharePointService.getList(ASSET_ASSIGNMENTS_LIST).items.getById(id)
      .select('Id', 'AssetID/Id').expand('AssetID').get();
    const assetId: number = assignment.AssetID ? Number(assignment.AssetID.Id) : 0;

    await SharePointService.getList(ASSET_ASSIGNMENTS_LIST).items.getById(id).delete();

    if (assetId) {
      const asset: any = await SharePointService.getList('IT_Assets').items
        .getById(assetId).select('CurrentAssignmentID').get();

      if (Number(asset.CurrentAssignmentID) === id) {
        await SharePointService.getList('IT_Assets').items.getById(assetId).update({
          AssetStatus: 'Available',
          CurrentHolderId: null,
          CurrentAssignmentID: null
        });
      }
    }
  }
}
