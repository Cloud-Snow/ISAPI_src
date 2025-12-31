using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Indicates the date that the current page was last modified.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("Use the last modified field value instead", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LastModifiedIndicator : WebControl
{
	/// <summary>Constructs an instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.LastModifiedIndicator" /> class.</summary>
	public LastModifiedIndicator()
	{
	}

	/// <param name="writer"></param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached != null)
		{
			DateTime date = contextualListItemCached.LastModifiedDate.ToUniversalTime();
			writer.Write(SPHttpUtility.HtmlEncode(SPUtility.FormatDate(ConsoleUtilities.ContextualWeb, date, SPDateFormat.DateTime)));
		}
	}
}
