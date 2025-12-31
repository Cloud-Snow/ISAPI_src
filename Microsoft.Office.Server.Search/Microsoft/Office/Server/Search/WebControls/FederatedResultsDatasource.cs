using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Represents the data source control used to retrieve the federated search results for the <see cref="T:Microsoft.Office.Server.Search.FederatedResultsWebPart" /> Web Part.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FederatedResultsDatasource : SearchResultsBaseDatasource
{
	private const string SummaryViewName = "Summary";

	private string _Location;

	/// <summary>Gets or sets the federated search location.</summary>
	/// <returns>The string containing the location name.</returns>
	public string Location
	{
		get
		{
			return _Location;
		}
		set
		{
			_Location = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.WebControls.FederatedResultsDatasource" /> class.</summary>
	/// <param name="ParentWebpart">The parent Web Part class from which <see cref="T:Microsoft.Office.Server.Search.WebControls.FederatedResultsDatasource" /> is derived.</param>
	public FederatedResultsDatasource(FederatedResultsWebPart ParentWebpart)
		: base(ParentWebpart)
	{
		base.View = new FederatedResultsDatasourceView(this, "Summary");
	}
}
