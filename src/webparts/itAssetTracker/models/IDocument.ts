export interface IDocument {
  Name: string; ServerRelativeUrl: string; TimeCreated?: string; TimeLastModified?: string;
  Length?: string; RelatedEntityType?: string; RelatedItemID?: number; DocumentType?: string;
}
export interface IDocumentUploadValues {
  file: File; relatedEntityType: string; relatedItemId: number; documentType: string;
}
