namespace Microsoft.SharePoint.Administration.Backup;

/// <summary>Specifies whether a site collection or a content component larger than a site collection; that is, a farm, Web service, Web application, or content database; is restored. </summary>
public enum SPRestoreType
{
	/// <summary>A component larger than a site collection is restored.</summary>
	Catastrophic,
	/// <summary>A site collection is restored.</summary>
	SiteCollection
}
