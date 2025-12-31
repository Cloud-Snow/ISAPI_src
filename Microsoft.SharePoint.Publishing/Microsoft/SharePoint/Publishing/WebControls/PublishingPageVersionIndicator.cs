using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Control that indicates the version of the current page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingPageVersionIndicator : WebControl
{
	internal const string SharedView = "Shared";

	internal const string PersonalView = "Personal";

	/// <summary>Creates an instance of the PublishingPageVersionIndicator class</summary>
	public PublishingPageVersionIndicator()
	{
	}

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		bool flag = true;
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached == null || !contextualListItemCached.HasFile)
		{
			flag = false;
		}
		if (flag)
		{
			writer.Write(ConsoleUtilities.GeneratePageDetailsHyperlinkOpenTag(contextualListItemCached, Page, CssClass, ID));
		}
		if (WebPartManager.GetCurrentWebPartManager(Page).Personalization.Scope == PersonalizationScope.User)
		{
			writer.Write(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("CurrentPageIsPersonalView")));
		}
		else if (contextualListItemCached == null || !contextualListItemCached.HasFile)
		{
			writer.Write(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("CurrentPageHasNoVersion", string.Empty)));
		}
		else if (contextualListItemCached.Level == SPFileLevel.Checkout)
		{
			writer.Write(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("CurrentPageIsCheckedOutVersion")));
		}
		else if (contextualListItemCached.Level == SPFileLevel.Draft)
		{
			if (ConsoleUtilities.ContextualList.EnableVersioning)
			{
				writer.Write(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("CurrentPageIsDraftVersion", contextualListItemCached.FileUIVersionLabel)));
			}
			else
			{
				writer.Write(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("CurrentPageIsDraftNoVersion")));
			}
		}
		else if (contextualListItemCached.Level == SPFileLevel.Published)
		{
			if (ConsoleUtilities.ContextualList.EnableVersioning)
			{
				writer.Write(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("CurrentPageIsPublishedVersion", contextualListItemCached.FileUIVersionLabel)));
			}
			else
			{
				writer.Write(SPHttpUtility.HtmlEncode(Resources.GetFormattedString("CurrentPageIsPublishedNoVersion")));
			}
		}
		if (flag)
		{
			writer.Write(ConsoleUtilities.GeneratePageDetailsHyperlinkCloseTag());
		}
	}
}
