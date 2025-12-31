using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>This type supports Windows SharePoint Services and is not intended to be used directly from your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class HtcMenuItemCollection : CollectionBase
{
	/// <param name="NewMenuItem"></param>
	public void Add(HtcMenuItem NewMenuItem)
	{
		if (NewMenuItem == null)
		{
			throw new ArgumentNullException();
		}
		base.List.Add(NewMenuItem);
	}

	/// <param name="Index"></param>
	public HtcMenuItem Item(int Index)
	{
		return base.List[Index] as HtcMenuItem;
	}

	public HtcMenuItemCollection()
	{
	}
}
