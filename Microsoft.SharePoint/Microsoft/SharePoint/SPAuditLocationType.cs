namespace Microsoft.SharePoint;

/// <summary>Specifies the actual location of a document in a SharePoint document library.</summary>
public enum SPAuditLocationType
{
	/// <summary>An invalid location.</summary>
	Invalid = -1,
	/// <summary>A location on the server.</summary>
	Url,
	/// <summary>A location on the client. This value is not used in Windows SharePoint Services 3.0.</summary>
	ClientLocation
}
