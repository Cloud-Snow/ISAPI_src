using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CopySharedPagePage : BasePublishingPage
{
	protected HyperLink editSharedTemplateLink;

	protected HyperLink viewPageUrlsLink;

	protected HyperLink editSingleInstanceLink;

	protected Literal pageTitle;

	protected Literal pageTitleinTitlePage;

	protected System.Web.UI.WebControls.Label pageDescription;

	protected System.Web.UI.WebControls.Label editSharedTemplateDescription;

	protected System.Web.UI.WebControls.Label editSingleInstanceDescription;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		ScriptLink.RegisterOnDemand(this, Page, "SP.UI.Dialog.js", localizable: false);
		if (base.IsPostBack)
		{
			return;
		}
		string valueToEncode = Resources.GetString("SwitchToAuthoringMode");
		string valueToEncode2 = Resources.GetString("EditFriendlyUrlPageDescription");
		pageTitle.Text = SPHttpUtility.HtmlEncode(valueToEncode);
		pageTitleinTitlePage.Text = SPHttpUtility.HtmlEncode(valueToEncode);
		pageDescription.Text = SPHttpUtility.HtmlEncode(valueToEncode2);
		editSharedTemplateLink.Text = Resources.GetString("EditFriendlyUrlPageTemplateButtonTitle");
		SPWeb pageWebToClose = null;
		IList<NavigationTerm> list = null;
		string text = FriendlyUrlUtilities.GetAdminPageUrlForCurrentTerm(SiteAdminPages.EditPageUrls, includeSourceUrls: true, preserveExistingUrls: true).ToString(HttpUrlEncoding.Uri);
		try
		{
			PublishingPage currentPage = null;
			Term friendlyUrlTerm = null;
			FriendlyUrlUtilities.GetContextPageAndTerm(TaxonomyNavigationContext.Current, base.Request, base.Site, base.Web, out currentPage, out friendlyUrlTerm, out pageWebToClose);
			list = TaxonomyNavigation.GetFriendlyUrlsForListItem(currentPage.ListItem, includeInheritedSettings: true);
			viewPageUrlsLink.Text = Resources.GetFormattedString("EditFriendlyUrlPageLinkToPageUrls", list.Count);
			viewPageUrlsLink.Target = "_blank";
		}
		finally
		{
			pageWebToClose?.Close();
		}
		TaxonomyNavigationContext current = TaxonomyNavigationContext.Current;
		if (current != null && current.FriendlyUrlTerm != null)
		{
			if (TaxonomyNavigation.DoesUserHaveNavigationAuthorPermissions(current.FriendlyUrlTerm.TermSet, base.Web))
			{
				editSharedTemplateDescription.Text = Resources.GetString("EditFriendlyUrlPageTemplateButtonDescription");
				NavigationTerm friendlyUrlTerm2 = current.FriendlyUrlTerm;
				editSingleInstanceLink.Text = Resources.GetFormattedString("EditFriendlyUrlPageSingleButtonTitle", friendlyUrlTerm2.TaxonomyName);
				editSingleInstanceDescription.Text = Resources.GetString("EditFriendlyUrlPageSingleButtonDescription");
			}
			else
			{
				editSharedTemplateDescription.Text = Resources.GetString("EditFriendlyUrlPageTemplateButtonDescriptionWithoutTermContext");
			}
		}
		else
		{
			editSharedTemplateDescription.Text = Resources.GetString("EditFriendlyUrlPageTemplateButtonDescriptionWithoutTermContext");
			if (list != null && list.Count > 0)
			{
				Term taxonomyTerm = list[0].GetTaxonomyTerm(new TaxonomySession(base.Site));
				text += ((text.IndexOf("?", StringComparison.Ordinal) == -1) ? "?" : "&");
				text += TaxonomyContext.GetUrlParamString(taxonomyTerm);
			}
		}
		viewPageUrlsLink.NavigateUrl = text;
	}
}
