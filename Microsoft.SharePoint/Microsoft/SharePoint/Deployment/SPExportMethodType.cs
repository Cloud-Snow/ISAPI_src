namespace Microsoft.SharePoint.Deployment;

/// <summary>Specifies whether an export operation is full or incremental.</summary>
public enum SPExportMethodType
{
	/// <summary>Export all objects.</summary>
	ExportAll,
	/// <summary>Export incremental changes only.</summary>
	ExportChanges
}
