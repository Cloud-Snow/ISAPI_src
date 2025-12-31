using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Represents a collection of Content Deployment Jobs.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentDeploymentJobCollection : ListItemBasedCollection<ContentDeploymentJob>
{
	protected internal override string MaxNumberItemsExceededErrorMsg => Resources.GetFormattedString("CDErrorMaxCDJobsExceededError", 2000u);

	/// <summary>Constructs a new ContentDeploymentJobCollection.</summary>
	/// <param name="listItems">SPListItemCollection object from which to wrap and construct a ContentDeploymentJobCollection object.</param>
	public ContentDeploymentJobCollection(SPListItemCollection listItems)
		: base(listItems)
	{
	}

	internal override ContentDeploymentJob CreateItemInstance()
	{
		return new ContentDeploymentJob(this);
	}

	internal override ContentDeploymentJob CreateItemInstance(object itemToWrap)
	{
		return new ContentDeploymentJob((SPListItem)itemToWrap, this);
	}
}
