using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies the ID of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; that is used when rendering the footer area of a list of posts on a mobile Web site. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobilePostsListNavigation : SPMobileListNavigation
{
	/// <summary>Gets the first part of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; ID.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the first part of the value of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt;'s ID attribute.</returns>
	public override string DefaultPrefix
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return "Moblog";
		}
	}

	/// <summary>Specifies the last two parts of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; ID.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the last two parts of the value of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt;'s ID attribute.</returns>
	public override string Suffix
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			string empty = string.Empty;
			int viewType = MoblogUtility.GetViewType();
			empty = ((viewType != 2) ? MoblogViewTypes.MyPosts.ToString() : MoblogViewTypes.AllPosts.ToString());
			return empty + ElementSeparator + "Navigation";
		}
	}

	/// <summary>Gets the full ID of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; specified by the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobilePostsListNavigation" />.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the full ID of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt;'s ID attribute.</returns>
	public override string DefaultTemplateName => Prefix + ElementSeparator + Suffix;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobilePostsListNavigation" /> class. </summary>
	public SPMobilePostsListNavigation()
	{
	}
}
