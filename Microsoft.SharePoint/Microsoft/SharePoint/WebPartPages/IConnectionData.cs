namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Enables connections data between provider and consumer interfaces when the provider interface depends on the consumer interface to get data.</summary>
public interface IConnectionData
{
	/// <summary>Allows an ASP.NET Web Part to specify that it requires data and that it wants to participate in the data-retrieval loop.</summary>
	bool GetRequiresData();

	/// <summary>Called during the data-retrieval loop when it is time to fetch data. GetData is used in conjunction with <see cref="M:Microsoft.SharePoint.WebPartPages.IConnectionData.GetRequiresData" />.</summary>
	void GetData();
}
