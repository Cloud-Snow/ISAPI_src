using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Represents a collection of Content Deployment Path objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentDeploymentPathCollection : ListItemBasedCollection<ContentDeploymentPath>
{
	protected internal override string MaxNumberItemsExceededErrorMsg => Resources.GetFormattedString("CDErrorMaxCDPathsExceededError", 2000u);

	/// <summary>Constructs a new Content Deployment Path Collection object.</summary>
	/// <param name="listItems">A SPListItemCollection object from which to wrap and construct a ContentDeploymentPathCollection object.</param>
	public ContentDeploymentPathCollection(SPListItemCollection listItems)
		: base(listItems)
	{
	}

	internal override ContentDeploymentPath CreateItemInstance()
	{
		return new ContentDeploymentPath(this);
	}

	internal override ContentDeploymentPath CreateItemInstance(object itemToWrap)
	{
		return new ContentDeploymentPath((SPListItem)itemToWrap, this);
	}
}
