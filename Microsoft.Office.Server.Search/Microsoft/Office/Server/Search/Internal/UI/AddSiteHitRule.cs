using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class AddSiteHitRule : SearchCentralAdminPageBase
{
	private const uint noThreadLimit = uint.MaxValue;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected PageLevelError pageLevelError;

	protected InputFormTextBox siteTextBox;

	protected InputFormTextBox threadLimitTextBox;

	protected InputFormTextBox timeLimitTextBox;

	protected InputFormRadioButton requestLimitDocs;

	protected InputFormRadioButton requestLimitTime;

	protected InputFormCustomValidator documentLimitValidator;

	protected InputFormCustomValidator timeLimitValidator;

	protected InputFormCustomValidator siteValidator;

	private void Page_PreRender(object sender, EventArgs e)
	{
		RegisterScripts();
		if (base.IsPostBack)
		{
			return;
		}
		siteTextBox.Focus();
		string text = base.Request.QueryString["rule"];
		if (text != null)
		{
			siteTextBox.Enabled = false;
			pageTitle.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddSiteHitRule_EditPageTitle_Text);
			pageHeader.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddSiteHitRule_EditPageTitle_Text);
			SiteHitRule siteHitRule = SearchService.Service.SiteHitRules[text];
			siteTextBox.Text = siteHitRule.Site;
			if (siteHitRule.Behavior == SiteHitRuleBehavior.SimultaneousRequests)
			{
				requestLimitDocs.Checked = true;
				requestLimitTime.Checked = false;
				InitThreadLimit((uint)siteHitRule.HitRate);
			}
			else if (siteHitRule.Behavior == SiteHitRuleBehavior.DelayBetweenRequests)
			{
				requestLimitTime.Checked = true;
				requestLimitDocs.Checked = false;
				timeLimitTextBox.Text = siteHitRule.HitRate.ToString(NumberFormatInfo.CurrentInfo);
				InitThreadLimit(uint.MaxValue);
			}
		}
		else
		{
			pageTitle.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddSiteHitRule_AddPageTitle_Text);
			pageHeader.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddSiteHitRule_AddPageTitle_Text);
			InitThreadLimit(uint.MaxValue);
		}
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid)
		{
			return;
		}
		string text = base.Request.QueryString["rule"];
		if (text != null)
		{
			SiteHitRule siteHitRule = SearchService.Service.SiteHitRules[text];
			if (requestLimitDocs.Checked)
			{
				siteHitRule.Behavior = SiteHitRuleBehavior.SimultaneousRequests;
				siteHitRule.HitRate = int.Parse(threadLimitTextBox.Text, NumberFormatInfo.CurrentInfo);
			}
			else if (requestLimitTime.Checked)
			{
				siteHitRule.Behavior = SiteHitRuleBehavior.DelayBetweenRequests;
				siteHitRule.HitRate = int.Parse(timeLimitTextBox.Text, NumberFormatInfo.CurrentInfo);
			}
			siteHitRule.Update();
		}
		else
		{
			string text2 = siteTextBox.Text;
			int num = -1;
			SiteHitRuleBehavior behavior;
			if (requestLimitDocs.Checked)
			{
				num = int.Parse(threadLimitTextBox.Text, NumberFormatInfo.CurrentInfo);
				behavior = SiteHitRuleBehavior.SimultaneousRequests;
			}
			else
			{
				if (!requestLimitTime.Checked)
				{
					return;
				}
				num = int.Parse(timeLimitTextBox.Text, NumberFormatInfo.CurrentInfo);
				behavior = SiteHitRuleBehavior.DelayBetweenRequests;
			}
			if (SearchService.Service.SiteHitRules.Exists(text2))
			{
				siteValidator.IsValid = false;
				siteValidator.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddSiteHitRule_Duplicate_Error);
				return;
			}
			try
			{
				SearchService.Service.SiteHitRules.Create(text2, num, behavior);
			}
			catch (ArgumentOutOfRangeException)
			{
				siteValidator.IsValid = false;
				siteValidator.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AddSiteHitRule_Invalid_Error);
				return;
			}
		}
		RedirectToManageSiteHitRulesPage();
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		RedirectToManageSiteHitRulesPage();
	}

	private void RedirectToManageSiteHitRulesPage()
	{
		SPUtility.Redirect("managesitehitrules.aspx", SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	private void InitThreadLimit(uint limit)
	{
		threadLimitTextBox.Text = ((limit != uint.MaxValue) ? limit : 8u).ToString(NumberFormatInfo.CurrentInfo);
	}

	private void RegisterScripts()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n                <script language='javascript'>\r\n                    if (_spBodyOnLoadFunctionNames == null)\r\n                    { \r\n                        _spBodyOnLoadFunctionNames = new Array();\r\n                    }\r\n                    _spBodyOnLoadFunctionNames.push('OnRequestTypeChange');\r\n                    ");
		stringBuilder.Append("\r\n                    function OnRequestTypeChange()\r\n                    {\r\n                        document.forms[0].elements['");
		stringBuilder.Append(threadLimitTextBox.ClientID);
		stringBuilder.Append("'].disabled = true;\r\n                        document.forms[0].elements['");
		stringBuilder.Append(timeLimitTextBox.ClientID);
		stringBuilder.Append("'].disabled = true;\r\n                        \r\n                        if(document.forms[0].elements['");
		stringBuilder.Append(requestLimitDocs.ClientID);
		stringBuilder.Append("'].checked)\r\n                        {\r\n                            document.forms[0].elements['");
		stringBuilder.Append(threadLimitTextBox.ClientID);
		stringBuilder.Append("'].disabled = false;\r\n                        }\r\n                        else if(document.forms[0].elements['");
		stringBuilder.Append(requestLimitTime.ClientID);
		stringBuilder.Append("'].checked)\r\n                        {\r\n                            document.forms[0].elements['");
		stringBuilder.Append(timeLimitTextBox.ClientID);
		stringBuilder.Append("'].disabled = false;\r\n                        }\r\n                    }\r\n\r\n                </script>");
		base.ClientScript.RegisterClientScriptBlock(GetType(), "__AddSiteRuleScripts__", stringBuilder.ToString());
	}

	public void RequestTimeLimitValidation(object source, ServerValidateEventArgs args)
	{
		args.IsValid = true;
		if (requestLimitTime.Checked)
		{
			if (!int.TryParse(timeLimitTextBox.Text, out var result))
			{
				args.IsValid = false;
			}
			if (result < 1 || result > 1000)
			{
				args.IsValid = false;
			}
		}
	}
}
