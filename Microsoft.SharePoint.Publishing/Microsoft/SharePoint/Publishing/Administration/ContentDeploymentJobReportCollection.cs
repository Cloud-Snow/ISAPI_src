using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Represents a collection of Content Deployment Report objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentDeploymentJobReportCollection : ListItemBasedReadOnlyCollection<ContentDeploymentJobReport>
{
	/// <summary>Constructs a new Content Deployment JobReportCollection object</summary>
	/// <param name="listItems">An SPListItemCollection to wrap and construct a Content Deployment JobReportCollection from.</param>
	public ContentDeploymentJobReportCollection(SPListItemCollection listItems)
		: base(listItems)
	{
	}

	internal override ContentDeploymentJobReport CreateItemInstance(object itemToWrap)
	{
		SPListItem listItem = (SPListItem)itemToWrap;
		ContentDeploymentJobReport contentDeploymentJobReport = new ContentDeploymentJobReport();
		contentDeploymentJobReport.Initialize(listItem, isNewlyCreated: false);
		return contentDeploymentJobReport;
	}
}
