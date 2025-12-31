using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditResultSource : SearchObjectAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected PageLevelError pageLevelWarning;

	protected HtmlGenericControl sourceInfoSection;

	protected EditResultSourceControl editResultSources;

	protected SPPageStatusSetter pageStatus;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Page.Request, "request");
		if (!_PageLevel.HasValue)
		{
			ErrorUtility.RedirectToStandardErrorPage(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectSearchObjectLevel), new object[1] { string.Empty }));
			return;
		}
		SearchObjectOwner pageOwner = _PageOwner;
		editResultSources.objectOwner = pageOwner;
		if (_PageLevel.Value == SearchObjectLevel.Ssa)
		{
			editResultSources.ssa = _SearchApplication as SearchServiceApplication;
		}
		else
		{
			editResultSources.ssaProxy = _SearchApplication as SearchServiceApplicationProxy;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode pageControlValues = CalculatePageMode();
		SetPageControlValues(pageControlValues);
		SetPageStatus(pageControlValues);
	}

	private void SetPageStatus(Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode pageMode)
	{
		if (pageMode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.AddSourceMode || pageMode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.CopySourceMode)
		{
			if (_PageLevel == SearchObjectLevel.SPSite)
			{
				string text = ((SPAlternateUrl.ContextUri != null) ? SPAlternateUrl.ContextUri.ToString() : string.Empty);
				string pageLevelParam = SearchObjectAdminPageBase.GetPageLevelParam(SearchObjectLevel.SPSite);
				string pageLevelParam2 = SearchObjectAdminPageBase.GetPageLevelParam(SearchObjectLevel.SPWeb);
				text = text.Replace(pageLevelParam, pageLevelParam2);
				string text2 = "<a href='" + HttpEncodingUtility.HtmlAttributeEncode(text) + "'>" + SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_SiteLevel_WarningLink)) + "</a>";
				string html = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_SiteLevel_Warning), new object[1] { text2 });
				pageStatus.AddStatus(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_StatusTitle), html, SPPageStatusColor.Blue);
			}
			else if (_PageLevel == SearchObjectLevel.SPSiteSubscription)
			{
				pageStatus.AddStatus(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_StatusTitle), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_TenantLevel_Warning), SPPageStatusColor.Blue);
			}
			else if (_PageLevel == SearchObjectLevel.Ssa)
			{
				pageStatus.AddStatus(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_StatusTitle), Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_SSALevel_Warning), SPPageStatusColor.Blue);
			}
		}
	}

	private void SetPageControlValues(Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode pageMode)
	{
		switch (pageMode)
		{
		case Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode:
			if (_PageLevel.Value == SearchObjectLevel.Ssa)
			{
				SearchServiceApplication searchServiceApplication2 = _SearchApplication as SearchServiceApplication;
				pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewResultSourceSSA_PageTitle_Text), new object[1] { searchServiceApplication2.Name }));
				pageHeader.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewResultSourceSSA_PageTitle_Text), new object[1] { searchServiceApplication2.Name }));
			}
			else
			{
				pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewResultSource_PageTitle_Text));
				pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewResultSource_PageTitle_Text));
			}
			pageLevelWarning.ErrorText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_ViewCredentialsWarning_Text);
			sourceInfoSection.Visible = false;
			return;
		case Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode:
			pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TestResultSource_PageTitle_Text));
			pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TestResultSource_PageTitle_Text));
			sourceInfoSection.Visible = false;
			return;
		case Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.EditSourceMode:
			if (_PageLevel.Value == SearchObjectLevel.Ssa)
			{
				SearchServiceApplication searchServiceApplication = _SearchApplication as SearchServiceApplication;
				pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSourceSSA_PageTitle_Text), new object[1] { searchServiceApplication.Name }));
				pageHeader.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSourceSSA_PageTitle_Text), new object[1] { searchServiceApplication.Name }));
			}
			else
			{
				pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_PageTitle_Text));
				pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_PageTitle_Text));
			}
			return;
		}
		if (_PageLevel.Value == SearchObjectLevel.Ssa)
		{
			SearchServiceApplication searchServiceApplication3 = _SearchApplication as SearchServiceApplication;
			pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddResultSourceSSA_PageTitle_Text), new object[1] { searchServiceApplication3.Name }));
			pageHeader.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddResultSourceSSA_PageTitle_Text), new object[1] { searchServiceApplication3.Name }));
		}
		else
		{
			pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddResultSource_PageTitle_Text));
			pageHeader.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddResultSource_PageTitle_Text));
		}
		if (pageMode == Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.CopySourceMode)
		{
			pageLevelWarning.ErrorText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.EditResultSource_CopyCredentialsWarning_Text);
		}
	}

	private Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode CalculatePageMode()
	{
		string value = base.Request.QueryString["sourceid"];
		string value2 = base.Request.QueryString["copymode"];
		string value3 = base.Request.QueryString["view"];
		string value4 = base.Request.QueryString["test"];
		if (!string.IsNullOrEmpty(value))
		{
			if (!string.IsNullOrEmpty(value2))
			{
				return Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.CopySourceMode;
			}
			if (!string.IsNullOrEmpty(value3))
			{
				return Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.ViewSourceMode;
			}
			if (!string.IsNullOrEmpty(value4))
			{
				return Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.TestSourceMode;
			}
			return Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.EditSourceMode;
		}
		return Microsoft.Office.Server.Search.Internal.UI.WebControls.ResultSourcePageMode.AddSourceMode;
	}
}
