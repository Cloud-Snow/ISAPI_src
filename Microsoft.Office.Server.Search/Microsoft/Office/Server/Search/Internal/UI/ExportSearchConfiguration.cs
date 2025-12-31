using System;
using System.IO;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ExportSearchConfiguration : SearchObjectAdminPageBase
{
	protected PageLevelError pageLevelError;

	protected Literal pageTitle;

	protected Literal pageTitleInTitleArea;

	private SearchObjectLevel level;

	private string requestedLevel;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Page.Request, "request");
		requestedLevel = Page.Request["level"];
		SearchObjectAdminPageBase.GetSearchObjectLevel(requestedLevel, out level);
	}

	protected override void OnLoad(EventArgs args)
	{
		base.OnLoad(args);
		WriteConfigToResponse();
	}

	private void WriteConfigToResponse()
	{
		try
		{
			Page.Response.ClearHeaders();
			Page.Response.ClearContent();
			SPWeb web = SPContext.Current.Web;
			if (web == null)
			{
				ULS.SendTraceTag(2098147u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SPContext.Current.Web is null");
				throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ExportSearchConfiguration_WebDoesNotExist_Error));
			}
			if (web.Site.WebApplication.BrowserFileHandling == SPBrowserFileHandling.Strict)
			{
				Page.Response.AppendHeader("X-Content-Type-Options", "nosniff");
				Page.Response.AppendHeader("X-Download-Options", "noopen");
			}
			string arg = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ExportSearchConfiguration_DefaultFileName_Text));
			string arg2 = ".xml";
			Page.Response.AppendHeader("Content-Disposition", "attachment;filename=\"" + SPHttpUtility.UrlEncodeFilenameForHttpHeader($"{arg}{arg2}") + "\"");
			Page.Response.ContentType = "text/xml";
			SearchObjectOwner owningScope = new SearchObjectOwner(level, web);
			SearchConfigurationPortability searchConfigurationPortability = new SearchConfigurationPortability();
			string value = searchConfigurationPortability.ExportSearchConfiguration(owningScope);
			StreamWriter streamWriter = new StreamWriter(base.Response.OutputStream);
			streamWriter.WriteLine(value);
			streamWriter.Flush();
			ULS.SendTraceTag(2098176u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Contents written to response stream. Sending it back (Response.End)");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2098177u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WriteConfigToResponse failed: exception {0}", ex.ToString());
			Page.Response.ClearHeaders();
			Page.Response.ClearContent();
			throw;
		}
		try
		{
			Page.Response.End();
		}
		catch (Exception)
		{
		}
	}
}
