using System;

namespace Microsoft.SharePoint.DocumentPreview;

public sealed class PreviewMetadataDocumentInfo
{
	public Guid TenantId { get; private set; }

	public Guid DocumentId { get; private set; }

	public long SearchDocumentId { get; private set; }

	public PreviewMetadataDocumentInfo(Guid tenantId, Guid documentId, long searchDocumentId)
	{
		TenantId = tenantId;
		DocumentId = documentId;
		SearchDocumentId = searchDocumentId;
	}
}
