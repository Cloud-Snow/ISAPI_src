using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Represents the data source control used to retrieve the federated search results for the <see cref="T:Microsoft.Office.Server.Search.TopFederatedResultsWebPart" /> Web Part.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TopFederatedResultsDatasource : SearchResultsBaseDatasource
{
	private const string TopAnswerViewName = "TopAnswer";

	private string _LocationPriorityList;

	/// <summary>Gets or sets the list of locations configured for the Top Federated Results Web Part, in priority order.</summary>
	/// <returns>A string containing the location names, separated by semi-colons (";"), in order of priority, (highest to lowest).</returns>
	public string LocationPriorityList
	{
		get
		{
			return _LocationPriorityList;
		}
		set
		{
			_LocationPriorityList = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.WebControls.TopFederatedResultsDatasource" /> class.</summary>
	/// <param name="ParentWebpart"></param>
	public TopFederatedResultsDatasource(TopFederatedResultsWebPart ParentWebpart)
		: base(ParentWebpart)
	{
		base.View = new TopFederatedResultsDatasourceView(this, "TopAnswer");
	}
}
