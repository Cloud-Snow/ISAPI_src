using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Renders a link to navigate user to either summary view page or detail view page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class WebPartMobilePageNavigation : SPMobileLinkNavigation
{
	private bool m_linkToDetailView;

	/// <summary>Gets or sets a value that determines whether the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPartMobilePageNavigation.GenerateUrl" /> method will return the URL of the detailed view page or the summary view page.</summary>
	/// <returns>true to specify that the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePageNavigation" /> object is a link to the detailed view page; false to specify that it is a link to the summary view page.</returns>
	public bool LinkToDetailView
	{
		get
		{
			return m_linkToDetailView;
		}
		set
		{
			m_linkToDetailView = value;
		}
	}

	/// <summary>Generates and returns the URL of either the detailed view page or the summary view page for the selected Web Part, based on the value of the <see cref="P:Microsoft.SharePoint.WebPartPages.WebPartMobilePageNavigation.LinkToDetailView" /> property.</summary>
	/// <returns>The URL of either the summary view page or the detailed view page of the selected Web Part.</returns>
	protected override string GenerateUrl()
	{
		string result = string.Empty;
		if (LinkToDetailView)
		{
			if (base.MobilePage is WebPartMobilePage { SelectedWebPartId: var selectedWebPartId })
			{
				result = WebPartMobileUtility.GetDetailViewPageUrl(Web, selectedWebPartId);
			}
		}
		else
		{
			string targetWebPartPageUrl = WebPartMobileUtility.GetTargetWebPartPageUrl();
			string webRelativeUrlFromUrl = Web.GetWebRelativeUrlFromUrl(targetWebPartPageUrl, includeQueryString: false, canonicalizeUrl: false);
			string urlToEncode = Web.Url + '/' + webRelativeUrlFromUrl;
			string url = SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: true, encodeUnicodeCharacters: true);
			result = SPMobileUtility.AppendMobileQueryString(url, redirectToMobilePage: true);
		}
		return result;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartMobilePageNavigation" /> class. </summary>
	public WebPartMobilePageNavigation()
	{
	}
}
