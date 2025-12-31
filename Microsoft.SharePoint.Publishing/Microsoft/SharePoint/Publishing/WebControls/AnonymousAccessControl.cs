using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class AnonymousAccessControl : WebControl
{
	private const string OnlineImage = "sitelaunchsharedanonymously.png";

	private const string OnlineImageKey = "sitelaunchsharedanonymously";

	private const string AnonymousSettingsPageName = "setanon.aspx";

	protected override void OnPreRender(EventArgs e)
	{
		RegisterScripts();
		base.OnPreRender(e);
	}

	protected override void RenderContents(HtmlTextWriter writer)
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null && SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.ManageWeb))
		{
			string text = Resources.GetString(ResourceFileType.STSTemplate, "cui_AnonyAccess");
			string attributeToEncode = Resources.GetString(ResourceFileType.STSTemplate, "cui_AnonyAccessToolTip");
			string text2 = "/" + SPUtility.ContextLayoutsFolder + "/images/";
			string themedImageUrl = SPUtility.GetThemedImageUrl(text2 + "sitelaunchsharedanonymously.png", "sitelaunchsharedanonymously");
			writer.Write("<a id=\"anonymous_settings_button\" title=\"" + HttpEncodingUtility.HtmlAttributeEncode(attributeToEncode) + "\" class=\"ms-promotedActionButton\" href=\"#\" onclick=\"javascript:ToggleAnonymousAccessControl();return false;\" >");
			writer.Write("<img class=\"ms-promotedActionButton-icon\" src=\"" + HttpEncodingUtility.HtmlAttributeEncode(themedImageUrl) + "\" alt=\"" + HttpEncodingUtility.HtmlAttributeEncode(text) + "\"/>");
			writer.Write("<span class=\"ms-promotedActionButton-text\">" + SPHttpUtility.HtmlEncode(text) + "</span>");
			writer.Write("</a>");
		}
		base.RenderContents(writer);
	}

	private void RegisterScripts()
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null && SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.ManageWeb))
		{
			string scriptLiteralToEncode = CommonUtilities.ConcatUrls(SPContext.Current.Web.ServerRelativeUrl, SPUtility.GetLayoutsFolder(SPContext.Current.Site), "setanon.aspx");
			string script = string.Format(CultureInfo.InvariantCulture, "function ToggleAnonymousAccessControl() {{\r\n                    OpenPopUpPage('{0}');\r\n                }}", new object[1] { SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) });
			SPPageContentManager.RegisterStartupScript(Page, typeof(AnonymousAccessControl), "AnonymousAccessControlFlag", script);
		}
	}
}
