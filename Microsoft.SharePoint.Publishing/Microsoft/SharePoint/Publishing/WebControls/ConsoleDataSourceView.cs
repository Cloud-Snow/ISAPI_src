using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the hierarchical data source view for use with the ConsoleDataSource object.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ConsoleDataSourceView : HierarchicalDataSourceView
{
	private ConsoleDataSource myOwner;

	private string myViewPath;

	internal ConsoleDataSourceView(ConsoleDataSource owner, string viewPath)
	{
		if (owner == null)
		{
			throw new ArgumentNullException("owner", Resources.GetString("ErrorNeedNonNullConsoleDataSource"));
		}
		myOwner = owner;
		myViewPath = viewPath;
	}

	/// <summary>Returns the ConsoleHierarchicalEnumerable object based on the root ConsoleNode object.</summary>
	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override IHierarchicalEnumerable Select()
	{
		if (myOwner.RootNode != null)
		{
			return new ConsoleHierarchicalEnumerable(myOwner.RootNode.ChildConsoleNodes);
		}
		return new ConsoleHierarchicalEnumerable(null);
	}
}
