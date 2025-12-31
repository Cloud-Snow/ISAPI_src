using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI.CentralAdmin;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class MSSWelcome : Base
{
	protected Literal pageSection1Text;

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		CssRegistration.Register("searchadmin.css");
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SetUrlInPageSection1();
		if (IsReDirected())
		{
			if (IsSearchApplicationReady())
			{
				Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition.ResetWelcomePage();
			}
			else
			{
				SPUtility.Redirect("/default.aspx", SPRedirectFlags.Static, HttpContext.Current);
			}
		}
	}

	private static bool IsSearchApplicationReady()
	{
		if (SearchService.Local == null)
		{
			ULS.SendTraceTag(1714777953u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "MSSWelcome.IsSearchApplicationReady failed: SearchService.Local is null.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchService));
		}
		if (SearchService.Local.SearchApplications == null)
		{
			ULS.SendTraceTag(1714777954u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "MSSWelcome.IsSearchApplicationReady failed: SearchService.Local.SearchApplications is null.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
		}
		return !SearchService.Local.SearchApplications.IsEmpty;
	}

	private bool IsReDirected()
	{
		string text = base.Request.QueryString["redirected"];
		if (text == "true")
		{
			return true;
		}
		return false;
	}

	private void SetUrlInPageSection1()
	{
		string text;
		if (IsSearchApplicationReady() && SearchService.Local.SearchApplications.Count == 1)
		{
			SearchServiceApplication searchServiceApplication = null;
			using (IEnumerator<SPServiceApplication> enumerator = SearchService.Local.SearchApplications.GetEnumerator())
			{
				if (enumerator.MoveNext())
				{
					SPServiceApplication current = enumerator.Current;
					searchServiceApplication = current as SearchServiceApplication;
				}
			}
			text = string.Format(CultureInfo.InvariantCulture, "/searchadministration.aspx?appid={0}", new object[1] { searchServiceApplication.Id });
		}
		else
		{
			text = "/searchfarmdashboard.aspx";
		}
		string valueToEncode = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchWelcomePage_PageSection1Heading_Text1), new object[1] { text });
		pageSection1Text.Text = SPHttpUtility.NoEncode(valueToEncode);
	}
}
