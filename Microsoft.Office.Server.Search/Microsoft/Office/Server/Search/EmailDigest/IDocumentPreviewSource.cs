namespace Microsoft.Office.Server.Search.EmailDigest;

internal interface IDocumentPreviewSource
{
	Microsoft.Office.Server.Search.EmailDigest.DocumentPreview GetDocumentPreview(Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document);
}
