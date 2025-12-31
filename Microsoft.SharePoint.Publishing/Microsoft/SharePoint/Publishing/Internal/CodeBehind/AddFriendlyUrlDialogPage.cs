using System;
using System.Security;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class AddFriendlyUrlDialogPage : BasePublishingPage
{
	protected Literal pageTitle;

	protected Literal pageTitleinTitlePage;

	protected System.Web.UI.WebControls.Label pageDescription;

	protected TaxonomyWebTaggingControl termSelectionControl;

	protected DelegateValidationControl termSelectionValidator;

	protected RadioButton currentRadioButton;

	protected RadioButton currentAndChildrenRadioButton;

	protected RadioButton currentAndSiblingsRadioButton;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.AddListItems;

	private bool IsCatalog
	{
		get
		{
			bool result = false;
			if (base.Request.QueryString != null && base.Request.QueryString["IsCatalog"] == "1")
			{
				result = true;
			}
			return result;
		}
	}

	private void TermSelectionValidationCallback(DelegateValidationControl validationControl)
	{
		string reason;
		if (string.IsNullOrEmpty(termSelectionControl.Text))
		{
			validationControl.IsValid = false;
			validationControl.ErrorMessage = Resources.GetString("AddFriendlyUrlDialogRequiredTermValueError");
		}
		else if (!termSelectionControl.Validate(out reason))
		{
			validationControl.IsValid = false;
			validationControl.ErrorMessage = reason;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		FriendlyUrlUtilities.ConfigureNavigationTermPicker(termSelectionControl);
		termSelectionValidator.ValidationCallback = TermSelectionValidationCallback;
		if (!base.IsPostBack)
		{
			bool isCatalog = IsCatalog;
			string empty = string.Empty;
			string empty2 = string.Empty;
			if (isCatalog)
			{
				empty = Resources.GetString("AddFriendlyUrlPageTitleForCatalog");
				empty2 = Resources.GetString("AddFriendlyUrlPageDescriptionForCatalog");
			}
			else
			{
				empty = Resources.GetString("AddFriendlyUrlPageTitle");
				empty2 = Resources.GetString("AddFriendlyUrlPageDescription");
			}
			pageTitle.Text = SPHttpUtility.HtmlEncode(empty);
			pageTitleinTitlePage.Text = SPHttpUtility.HtmlEncode(empty);
			pageDescription.Text = SPHttpUtility.HtmlEncode(empty2);
			termSelectionControl.Text = SPHttpUtility.HtmlEncode(empty2);
		}
	}

	protected void ButtonSave_Click(object sender, EventArgs e)
	{
		ULS.SendTraceTag(3539549u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Smooth Page Creation: add friendly URL #IsCatalog:{0},IsValid:{1}", IsCatalog, base.IsValid);
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		bool isCatalog = IsCatalog;
		if (!base.IsValid)
		{
			return;
		}
		Term friendlyUrlTerm = null;
		PublishingPage currentPage = null;
		SPWeb pageWebToClose = null;
		try
		{
			TaxonomyNavigationContext current = TaxonomyNavigationContext.Current;
			FriendlyUrlUtilities.GetContextPageAndTerm(current, base.Request, base.Site, base.Web, out currentPage, out friendlyUrlTerm, out pageWebToClose);
			NavigationTermSetItem contextTermOrTermSet = FriendlyUrlUtilities.GetContextTermOrTermSet(nullIfMissing: true);
			if (currentPage != null && contextTermOrTermSet != null)
			{
				TaxonomySession taxonomySession = TaxonomyNavigation.CreateTaxonomySessionForEdit(base.Web);
				using (TaxonomyNavigation.BeginElevationIfAuthorized(taxonomySession))
				{
					if (!isCatalog)
					{
						Term taxonomyTerm = FriendlyUrlUtilities.GetTaxonomyTerm(termSelectionControl, taxonomySession);
						NavigationTerm asResolvedByView = NavigationTerm.GetAsResolvedByView(taxonomyTerm, contextTermOrTermSet.View);
						FriendlyUrlUtilities.SetFriendlyUrlForNavTerm(currentPage, asResolvedByView, currentAndChildrenRadioButton.Checked, currentAndSiblingsRadioButton.Checked, string.Empty, isCatalog: false, doResetChildren: true);
						taxonomyTerm.TermStore.CommitAll();
						TaxonomyNavigation.FlushTermSetFromCache(base.Web, taxonomyTerm.TermSet);
					}
					else
					{
						Term taxonomyTerm2 = FriendlyUrlUtilities.GetTaxonomyTerm(termSelectionControl, taxonomySession);
						NavigationTerm asResolvedByView2 = NavigationTerm.GetAsResolvedByView(taxonomyTerm2, contextTermOrTermSet.View);
						FriendlyUrlUtilities.SetFriendlyUrlForNavTerm(currentPage, asResolvedByView2, currentAndChildrenRadioButton.Checked, currentAndSiblingsRadioButton.Checked, string.Empty, isCatalog: true, doResetChildren: true);
						taxonomyTerm2.TermStore.CommitAll();
						TaxonomyNavigation.FlushTermSetFromCache(base.Web, taxonomyTerm2.TermSet);
					}
				}
			}
			else
			{
				string text = "unknown";
				if (currentPage != null)
				{
					text = currentPage.Uri.ToString();
				}
				ULS.SendTraceTag(2195920u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Unable to add friendly URL for page at location: '{0}'", text);
			}
		}
		catch (UnauthorizedAccessException ex)
		{
			termSelectionValidator.IsValid = false;
			termSelectionValidator.ErrorMessage = ex.Message;
			return;
		}
		finally
		{
			pageWebToClose?.Close();
		}
		CloseForm();
	}

	private void CloseForm()
	{
		if (base.Request.QueryString["IsDlg"] == "1")
		{
			CloseDialog();
			return;
		}
		FinishUrl = base.CurrentPublishingWeb.Web.ServerRelativeUrl;
		string url = FinishUrl;
		SPUtility.Redirect(url, SPRedirectFlags.Default, Context);
	}
}
