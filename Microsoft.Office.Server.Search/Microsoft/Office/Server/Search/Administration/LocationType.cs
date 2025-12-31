namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies the type of federated search location.</summary>
public enum LocationType
{
	/// <summary>A local Office SharePoint Server 2007 site.</summary>
	LocalSharepoint = 0,
	/// <summary>An OpenSearch location.</summary>
	OpenSearch = 2,
	/// <summary />
	FASTSearch = 5,
	/// <summary>Reserved for future use.</summary>
	Custom = 255
}
