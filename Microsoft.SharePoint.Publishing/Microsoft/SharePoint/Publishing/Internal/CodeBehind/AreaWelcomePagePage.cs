using System;
using System.IO;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Publishing.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class AreaWelcomePagePage : BasePublishingPage
{
	private const string InitialWelcomePageValueKey = "InitialWelcomePageValue";

	private const string FormsFolderName = "forms";

	protected AssetUrlSelector areaWelcomePageSelector;

	protected DelegateValidationControl welcomePageValidation;

	protected Button buttonCancel;

	public static readonly SPBasePermissions RequiredRightsMask = SPBasePermissions.ApplyThemeAndBorder;

	private SPFile validatedWelcomePage;

	protected override SPBasePermissions RightsRequired => RequiredRightsMask;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		welcomePageValidation.ValidationCallback = WelcomePageValidationCallback;
		if (!Page.IsPostBack)
		{
			PublishingWeb currentPublishingWeb = base.CurrentPublishingWeb;
			string text = "";
			text = ((currentPublishingWeb.DefaultPage == null) ? CommonUtilities.ConvertToAbsoluteUrl(currentPublishingWeb.Web.ServerRelativeUrl, currentPublishingWeb.Web.Site) : CommonUtilities.ConvertToAbsoluteUrl(currentPublishingWeb.DefaultPage.ServerRelativeUrl, currentPublishingWeb.Web.Site));
			areaWelcomePageSelector.AssetUrl = text;
			ViewState["InitialWelcomePageValue"] = text;
			if (TaxonomyNavigation.AreFriendlyUrlsEnabledForWeb(base.Web))
			{
				Validate();
			}
		}
		ConfigureCancelButton(buttonCancel);
	}

	protected void ButtonOkUpdatePageClick(object sender, EventArgs e)
	{
		string strB = (ViewState["InitialWelcomePageValue"] as string).Trim();
		if (Page.IsValid)
		{
			if (areaWelcomePageSelector.AssetUrl.Trim().CompareTo(strB) != 0)
			{
				PublishingWeb currentPublishingWeb = base.CurrentPublishingWeb;
				currentPublishingWeb.DefaultPage = validatedWelcomePage;
				currentPublishingWeb.Update();
			}
			CloseDialogOrRedirectToFinishUrl();
		}
	}

	private static bool IsFormPage(SPFile welcomePageFile)
	{
		SPFolder parentFolder = welcomePageFile.ParentFolder;
		if (parentFolder.Name.Equals("forms", StringComparison.OrdinalIgnoreCase))
		{
			return parentFolder.ParentFolder.ServerRelativeUrl == parentFolder.DocumentLibrary.RootFolder.ServerRelativeUrl;
		}
		return false;
	}

	private void WelcomePageValidationCallback(DelegateValidationControl validationControl)
	{
		validatedWelcomePage = null;
		string errorMessage = Resources.GetString("ErrorInvalidWelcomePage");
		PublishingWeb currentPublishingWeb = base.CurrentPublishingWeb;
		string assetUrl = areaWelcomePageSelector.AssetUrl;
		if (!string.IsNullOrEmpty(assetUrl))
		{
			try
			{
				SPFile file = currentPublishingWeb.Web.GetFile(assetUrl);
				if (file.Exists)
				{
					if (IsFormPage(file))
					{
						errorMessage = Resources.GetString("ErrorInvalidFormsWelcomePage");
					}
					else if (TaxonomyNavigation.AreFriendlyUrlsEnabledForWeb(base.Web))
					{
						if (TaxonomyNavigation.IsValidTargetForRootFriendlyUrl(base.Web, file.ServerRelativeUrl))
						{
							validatedWelcomePage = file;
						}
						else
						{
							errorMessage = Resources.GetString("ErrorInvalidRootFriendlyUrl");
						}
					}
					else
					{
						validatedWelcomePage = file;
					}
				}
			}
			catch (SPException)
			{
			}
			catch (FileNotFoundException)
			{
			}
			catch (ArgumentException)
			{
			}
		}
		if (validatedWelcomePage != null)
		{
			validationControl.IsValid = true;
			return;
		}
		validationControl.IsValid = false;
		validationControl.ErrorMessage = errorMessage;
	}
}
