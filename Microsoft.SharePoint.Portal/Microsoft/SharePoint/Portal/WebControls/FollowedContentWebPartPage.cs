using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class FollowedContentWebPartPage : PersonalWebPartPage
{
	private const string NewSiteLinkID = "newSiteLink";

	protected Literal linkNewSite;

	protected Literal linkNewSiteRedirectToDocuments;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		checked
		{
			if (linkNewSite != null && SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.CreateSSCSite))
			{
				SPWebApplication webApplication = SPContext.Current.Site.WebApplication;
				if (SPContext.Current.Site.SiteSubscription == null || !SPSelfServiceCreateHelper.GetShowStartASiteMenuItemFromTenant(SPContext.Current.Site.SiteSubscription, out var showStartASiteMenuItem))
				{
					showStartASiteMenuItem = webApplication.ShowStartASiteMenuItem;
				}
				if (showStartASiteMenuItem)
				{
					StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
					HtmlTextWriter htmlTextWriter = new HtmlTextWriter(stringWriter);
					htmlTextWriter.AddAttribute("class", "ms-contentFollowing-newSiteContainer ms-myPlacesHub-newSiteContainer mslist-addnew ms-textXLarge ms-soften");
					htmlTextWriter.RenderBeginTag("div");
					string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,SitesPage_NewLink", null, (uint)CultureInfo.CurrentUICulture.LCID);
					string localizedString2 = SPUtility.GetLocalizedString("$Resources:spscore,SitesPage_NewSiteLink", null, (uint)CultureInfo.CurrentUICulture.LCID);
					CultureInfo invariantCulture = CultureInfo.InvariantCulture;
					string format = SPResource.GetString(CultureInfo.CurrentUICulture, "SscDlgTitle");
					object[] args = new object[2];
					string scriptLiteralToEncode = string.Format(invariantCulture, format, args);
					string value = "SP.QoS.WriteUserEngagement('Sites_NewSiteClick');SP.SOD.execute('sp.ui.dialog.js','SP.UI.ModalDialog.showModalDialog',{delayAppearance: true, dialogReturnValueCallback: function(dialogResult, returnValue) { if (dialogResult == SP.UI.DialogResult.cancel) SP.QoS.WriteUserEngagement('Sites_SiteCreateDialogCanceled'); }, url: '" + SPHttpUtility.EcmaScriptStringLiteralEncode(webApplication.GetSelfServiceCreationPageUrl(SPContext.Current.Web)) + "?Context=Site&CreateFromSiteMaster=true', title: '" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "'}); CancelEvent(event); return false;";
					htmlTextWriter.AddAttribute("class", "ms-heroCommandLink");
					htmlTextWriter.AddAttribute("href", "#");
					htmlTextWriter.AddAttribute("onclick", value);
					htmlTextWriter.AddAttribute("id", "newSiteLink");
					htmlTextWriter.AddAttribute("title", localizedString2);
					htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.A);
					htmlTextWriter.AddAttribute("class", "ms-list-addnew-imgSpan20");
					htmlTextWriter.RenderBeginTag("span");
					htmlTextWriter.AddAttribute("class", "ms-list-addnew-img20");
					htmlTextWriter.AddAttribute("alt", localizedString2);
					htmlTextWriter.AddAttribute("src", SPUtility.GetLayoutsFolder(SPContext.Current.Web) + "/images/spcommon.png");
					htmlTextWriter.RenderBeginTag("img");
					htmlTextWriter.RenderEndTag();
					htmlTextWriter.RenderEndTag();
					htmlTextWriter.AddAttribute("class", "ms-lowercase");
					htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Span);
					htmlTextWriter.WriteEncodedText(localizedString);
					htmlTextWriter.RenderEndTag();
					htmlTextWriter.RenderEndTag();
					htmlTextWriter.RenderEndTag();
					linkNewSite.Text = stringWriter.ToString();
				}
			}
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null)
		{
			current.CommandUIVisible = false;
			current.TrimById("Ribbon.ListItem");
			current.TrimById("Ribbon.List");
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.MoveSearchToLeftNav) && ProfilePropertyImage.IsSitesPage(SPAlternateUrl.ContextUri, SPContext.Current.List))
		{
			Control master = base.Master;
			Control control = null;
			if (master != null)
			{
				control = master.FindControl(MySitePublicWebPartPage.SearchboxLeftNavPlaceHolder);
			}
			if (control != null)
			{
				Control control2 = control.FindControl("searchboxInLeftNav");
				if (control2 != null)
				{
					control2.Visible = false;
				}
			}
		}
		base.OnPreRender(e);
	}
}
