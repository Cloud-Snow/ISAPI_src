using System;
using System.IO;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class MyProjects : PersonalAdminPage
{
	private const string c_ProjectUrlEnding = "/sites/pwa";

	protected void Page_Load(object sender, EventArgs args)
	{
		SPSiteInfo sPSiteInfo = null;
		using (new SPMonitoredScope("MyProjects::PageLoad Finding PWA Redirect Url"))
		{
			SPSiteQuery sPSiteQuery = new SPSiteQuery(SPContext.Current.Site.WebApplication);
			if (SPContext.Current.SiteSubscription != null)
			{
				sPSiteQuery.SiteSubscriptionId = SPContext.Current.SiteSubscription.Id;
				ULS.SendTraceTag(5609690u, ULSCat.msoulscat_MyProjects, ULSTraceLevel.Verbose, "Created SPSiteQuery to enumerate PWA sites in [SiteSubscriptionId={0}]", SPContext.Current.SiteSubscription.Id);
			}
			else
			{
				ULS.SendTraceTag(5609691u, ULSCat.msoulscat_MyProjects, ULSTraceLevel.Verbose, "Created SPSiteQuery to enumerate PWA sites in [WebApplication={0}]", SPContext.Current.Site.WebApplication.Name);
			}
			SPSiteInfoCollection sPSiteInfoCollection = sPSiteQuery.Execute();
			foreach (SPSiteInfo item in sPSiteInfoCollection)
			{
				if (item.Path.EndsWith("/sites/pwa", StringComparison.OrdinalIgnoreCase))
				{
					ULS.SendTraceTag(5609692u, ULSCat.msoulscat_MyProjects, ULSTraceLevel.Verbose, "Found a PWA Site [Url={0}].", item.Path);
					sPSiteInfo = item;
					break;
				}
			}
		}
		if (sPSiteInfo != null)
		{
			try
			{
				ULS.SendTraceTag(5609693u, ULSCat.msoulscat_MyProjects, ULSTraceLevel.Verbose, "Resolving the SpSiteInfo into SpSite [Id={0}].", sPSiteInfo.SiteId);
				using (new SPSite(sPSiteInfo.SiteId))
				{
					ULS.SendTraceTag(5609694u, ULSCat.msoulscat_MyProjects, ULSTraceLevel.Verbose, "Resolved the SpSiteInfo into SpSite [Id={0}].", sPSiteInfo.SiteId);
				}
			}
			catch (FileNotFoundException ex)
			{
				ULS.SendTraceTag(5609695u, ULSCat.msoulscat_MyProjects, ULSTraceLevel.Medium, "Could not resolve SpSiteInfo into SpSite. [Message={0}][Exception={1}]", ex.Message, ex.ToString());
				sPSiteInfo = null;
			}
		}
		if (sPSiteInfo != null)
		{
			HttpContext.Current.Response.Redirect(SPUtility.ConcatUrls(sPSiteInfo.Path, "/default.aspx"));
			return;
		}
		ULS.SendTraceTag(5609696u, ULSCat.msoulscat_MyProjects, ULSTraceLevel.Medium, "PWA Site was not found, loading PageNotReady message.");
		SPUtility.RedirectToErrorPage(StringResourceManager.GetString(LocStringId.MyProjects_ProjectsPageNotReadyTitle), StringResourceManager.GetString(LocStringId.MyProjects_ProjectsPageNotReadyDesc), null, null, isDetailsShown: false, HttpContext.Current);
	}
}
