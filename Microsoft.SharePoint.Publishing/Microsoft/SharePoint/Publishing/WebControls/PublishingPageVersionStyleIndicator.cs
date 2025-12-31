using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Cascading style sheet (CSS) style name, based on the current version of the page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingPageVersionStyleIndicator : WebControl
{
	private string majorVersionStyle;

	private string minorVersionStyle;

	private string checkedOutVersionStyle;

	/// <summary>Style name to render when the current page is a published version.</summary>
	/// <returns>A string that represents the name of the style to be used when the current page is a published version.</returns>
	public string MajorVersionStyle
	{
		get
		{
			return majorVersionStyle;
		}
		set
		{
			majorVersionStyle = value;
		}
	}

	/// <summary>Style name to render when the current page is a draft version.</summary>
	/// <returns>A string that represents the name of the style to be used when the current page is a draft version.</returns>
	public string MinorVersionStyle
	{
		get
		{
			return minorVersionStyle;
		}
		set
		{
			minorVersionStyle = value;
		}
	}

	/// <summary>Style name to render when the current page is a checked-out version.</summary>
	/// <returns>A string that represents the name of the style to be used when the current page is a checked-out version.</returns>
	public string CheckedOutVersionStyle
	{
		get
		{
			return checkedOutVersionStyle;
		}
		set
		{
			checkedOutVersionStyle = value;
		}
	}

	/// <summary>Creates an instance of the PublishingPageVersionStyleIndicator class.</summary>
	public PublishingPageVersionStyleIndicator()
	{
		majorVersionStyle = string.Empty;
		minorVersionStyle = string.Empty;
		checkedOutVersionStyle = string.Empty;
	}

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached == null || !contextualListItemCached.HasFile)
		{
			writer.Write(SPHttpUtility.HtmlEncode(majorVersionStyle));
		}
		else if (contextualListItemCached.Level == SPFileLevel.Checkout)
		{
			writer.Write(SPHttpUtility.HtmlEncode(checkedOutVersionStyle));
		}
		else if (contextualListItemCached.Level == SPFileLevel.Draft)
		{
			writer.Write(SPHttpUtility.HtmlEncode(minorVersionStyle));
		}
		else if (contextualListItemCached.Level == SPFileLevel.Published)
		{
			writer.Write(SPHttpUtility.HtmlEncode(majorVersionStyle));
		}
	}
}
