using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class FixupRedirectPage : UnsecuredLayoutsPageBase
{
	protected override void OnLoad(EventArgs e)
	{
		RedirectPage();
	}

	internal void RedirectPage()
	{
		HttpUrlBuilder httpUrlBuilder = null;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("PublishingFixupRedirectPage_OnLoad", TaggingUtilities.ReserveTag(7222667u), TaggingUtilities.ReserveTag(7222668u), TaggingUtilities.ReserveTag(7222669u));
		try
		{
			HttpUrlBuilder pageUrl = new HttpUrlBuilder(CommonUtilities.CurrentUri);
			httpUrlBuilder = TaxonomyNavUrlFixup.DecodeRedirectPageUrl(base.Site, pageUrl);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1624194u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "FixupRedirect.aspx: Unable to resolve target URL: " + ex.Message);
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7222670u), ex);
			CommonUtilities.SendFileNotFoundResponse(this);
			return;
		}
		if (httpUrlBuilder == null)
		{
			ULS.SendTraceTag(1624195u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "FixupRedirect.aspx: Unable to resolve target URL");
			CommonUtilities.SendFileNotFoundResponse(this);
		}
		else
		{
			ULS.SendTraceTag(132040u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "FixupRedirect.aspx: Redirecting to " + httpUrlBuilder.ToString());
			sPReliabilityMonitor.Success();
			SPUtility.Redirect(httpUrlBuilder.ToString(), SPRedirectFlags.UseSource, Context);
		}
	}
}
