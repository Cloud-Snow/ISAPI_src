using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies the file name and URL of a page to which a mobile device should be redirected. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("Use SPMobileHomePageRedirection instead.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileUrlRedirection : SPMobileComponent
{
	private string m_PageFileName = string.Empty;

	private string m_Url = string.Empty;

	/// <summary>Gets (if the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileUrlRedirection.PageFileName" /> property is not set) the file name of the page to which the mobile device should be redirected. </summary>
	/// <returns>A <see cref="T:System.String" /> that specifies the default page to which a mobile device should be redirected if the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileUrlRedirection.PageFileName" /> property is not set.</returns>
	public string DefaultPageFileName => "default.aspx";

	/// <summary>Gets or sets the file name of the page to which the mobile device should be redirected. </summary>
	/// <returns>A <see cref="T:System.String" /> that specifies the page to which a mobile device should be redirected.</returns>
	public string PageFileName
	{
		get
		{
			if (string.IsNullOrEmpty(m_PageFileName))
			{
				m_PageFileName = DefaultPageFileName;
			}
			return m_PageFileName;
		}
		set
		{
			m_PageFileName = value;
		}
	}

	/// <summary>Gets or sets the URL of the page to which a mobile device should be redirected. </summary>
	/// <returns>A <see cref="T:System.String" /> that specifies the page to which a mobile device should be redirected.</returns>
	public string Url
	{
		get
		{
			if (string.IsNullOrEmpty(m_Url))
			{
				string url = SPMobileUtility.GetApplicationPath(Web) + PageFileName;
				url = ((!SPMobileUtility.SPMobileShouldBeBypassedForCurrentRequest()) ? SPMobileUtility.AppendMobileQueryString(url, redirectToMobilePage: true) : SPMobileUtility.AppendMobileQueryString(url, redirectToMobilePage: false));
				m_Url = SPHttpUtility.UrlPathEncode(url, allowHashParameter: true, encodeUnicodeCharacters: true);
			}
			return m_Url;
		}
		set
		{
			m_Url = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		SPMobileUtility.Redirect(Url, SPRedirectFlags.DoNotEncodeUrl, Context);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileUrlRedirection" /> class. </summary>
	public SPMobileUrlRedirection()
	{
	}
}
