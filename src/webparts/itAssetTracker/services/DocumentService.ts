// import { sp } from '@pnp/sp';
// import { IDocument } from '../models/IDocument';
// export const DOCUMENT_LIBRARY_TITLE: string = 'ITAM_Documents';
// export class DocumentService {
//   public static async getAll(): Promise<IDocument[]> {
//     const rows: any[] = await sp.web.lists.getByTitle(DOCUMENT_LIBRARY_TITLE).rootFolder.files
//       .select('Name','ServerRelativeUrl','TimeCreated','TimeLastModified','Length').get();
//     return rows as IDocument[];
//   }
//   public static async upload(file: File, relatedEntityType: string, relatedItemId: number, documentType: string): Promise<void> {
//     if (!file) { throw new Error('Choose a file to upload.'); }
//     const folder: any = sp.web.lists.getByTitle(DOCUMENT_LIBRARY_TITLE).rootFolder;
//     const result: any = await folder.files.add(file.name, file, true);
//     const item: any = await result.file.getItem();
//     await item.update({ RelatedEntityType: relatedEntityType || '', RelatedItemID: Number(relatedItemId || 0), DocumentType: documentType || '' });
//   }
// }
