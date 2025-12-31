using System;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public abstract class VariationLabelsPage : BasePublishingPage, IPostBackEventHandler
{
	internal const string Url = "VariationLabels.aspx";

	protected Literal browserWindowTitle;

	protected Literal pageTitle;

	protected Literal pageDescription;

	protected Literal pageError;

	protected ToolBarButton variationLabelsNewToolBarButton;

	protected ToolBarButton variationLabelsCreateHierarchiesToolBarButton;

	protected ToolBarButton variationLabelsVariationSettingsButton;

	protected ToolBarButton variationLabelsVariationLogsButton;

	protected SPGridView variationLabelsGridView;

	protected HyperLink targetLink;

	protected Label targetLabel;

	protected SPDataSource listItemDataSource;

	protected MenuTemplate variationLabelMenuTemplate;

	protected MenuItemTemplate variationLabelMenuView;

	protected MenuItemTemplate variationLabelMenuEdit;

	protected MenuItemTemplate variationLabelMenuDelete;

	private CachedVariationSettings varSettings;

	protected override bool RequireSiteAdministrator => true;

	protected override void OnLoad(EventArgs args)
	{
		base.OnLoad(args);
		SPSite site = SPContext.Current.Site;
		listItemDataSource.List = CachedVariationSettings.GetVariationLabelsList(site.RootWeb);
		bool newLabelUrl = false;
		if (site.CompatibilityLevel >= 15)
		{
			CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(site.ID);
			foreach (VariationLabel value in cachedVariationSettings.AllLabels.Values)
			{
				if (value.IsSource)
				{
					newLabelUrl = true;
					break;
				}
			}
			variationLabelsVariationSettingsButton.NavigateUrl = "VariationSettings.aspx";
			variationLabelsVariationLogsButton.NavigateUrl = "VariationLogs.aspx";
		}
		SetNewLabelUrl(newLabelUrl);
		variationLabelsCreateHierarchiesToolBarButton.Click += HandleCreateVariationHierarchies;
		EnsureChildControls();
		SPMenuField sPMenuField = (SPMenuField)variationLabelsGridView.Columns[0];
		sPMenuField.TextFields = "Label";
		varSettings = new CachedVariationSettings(SPContext.Current.Site, SPContext.Current.Site.Zone);
		foreach (GridViewRow row in variationLabelsGridView.Rows)
		{
			HyperLink hyperLink = row.FindControl("labelUrlLink") as HyperLink;
			Label label = row.FindControl("labelDisplay") as Label;
			if (hyperLink != null && label != null)
			{
				label.Visible = false;
			}
			if (hyperLink != null && string.IsNullOrEmpty(hyperLink.NavigateUrl))
			{
				hyperLink.Enabled = false;
				hyperLink.Visible = false;
				label.Visible = true;
			}
		}
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		CommonUtilities.ConfirmNotNull(eventArgument, "eventArgument");
		string[] array = eventArgument.Split(',');
		if (array == null || array.Length != 2)
		{
			return;
		}
		string text = array[0];
		string s = array[1];
		string text2;
		if ((text2 = text) == null || !(text2 == "delete"))
		{
			return;
		}
		int num = -1;
		try
		{
			num = int.Parse(s, CultureInfo.InvariantCulture);
		}
		catch (FormatException)
		{
			num = -1;
		}
		if (num > 0)
		{
			SPList variationLabelsList = CachedVariationSettings.GetVariationLabelsList(SPContext.Current.Site.RootWeb);
			SPListItem sPListItem = null;
			try
			{
				sPListItem = variationLabelsList.GetItemById(num);
			}
			catch (ArgumentException)
			{
				pageError.Text = Resources.GetString("VariationLabelsListAlreadyDeleted");
				return;
			}
			VariationLabel variationLabel = VariationLabel.GetVariationLabel(sPListItem);
			if (SPContext.Current.Site.CompatibilityLevel >= 15)
			{
				SetNewLabelUrl(!variationLabel.IsSource);
			}
			if (!variationLabel.IsHierarchyCreated)
			{
				sPListItem.Delete();
			}
			else
			{
				VariationLabel.MarkAsPendingDeletion(sPListItem);
				VariationWorkItemHelper.EnqueueLabelDeleteWorkItem(SPContext.Current.Site, SPContext.Current.Web, variationLabel);
			}
			SPUtility.Redirect(HttpContext.Current.Request.RawUrl, SPRedirectFlags.Default, HttpContext.Current);
		}
	}

	private void SetNewLabelUrl(bool isSourceLabelCreated)
	{
		SPSite site = SPContext.Current.Site;
		string text = site.ServerRelativeUrl;
		if (text == "/")
		{
			text = string.Empty;
		}
		string layoutsFolder = SPUtility.GetLayoutsFolder(site);
		if (!isSourceLabelCreated || site.CompatibilityLevel < 15)
		{
			variationLabelsNewToolBarButton.NavigateUrl = text + "/" + layoutsFolder + "/VariationLabel.aspx?mode=add&Source=" + SPHttpUtility.UrlKeyValueEncode(text + "/" + layoutsFolder + "/VariationLabels.aspx") + "&CancelSource=" + SPHttpUtility.UrlKeyValueEncode(text + "/" + layoutsFolder + "/VariationLabels.aspx");
		}
		else
		{
			variationLabelsNewToolBarButton.NavigateUrl = text + "/" + layoutsFolder + "/VariationLabelWizard.aspx";
		}
	}

	internal static void EnqueueCreateHierarchiesWorkItemAndRedirectToSubmitVariationsPage(BasePublishingPage page, Literal pageError)
	{
		int lastUnspawnedLabelId = 0;
		using (VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(page.Site))
		{
			if (variationSettings.RootPublishingWeb == null)
			{
				pageError.Text = Resources.GetString("VariationLabelsCreateHierarchiesErrorNoRootVarWeb");
				return;
			}
			if (variationSettings.Labels.Count == 0)
			{
				pageError.Text = Resources.GetString("VariationLabelsCreateHierarchiesErrorNoLabels");
				return;
			}
			if (variationSettings.SourceLabel == null)
			{
				pageError.Text = Resources.GetString("VariationLabelsCreateHierarchiesErrorNoBaseLabel");
				return;
			}
			if (variationSettings.UnspawnedLabels.Count <= 0)
			{
				pageError.Text = Resources.GetString("VariationLabelsCreateHierarchiesErrorNoUnspawnedLabels");
				return;
			}
			string text = CommonUtilities.ConcatUrls(variationSettings.RootPublishingWeb.Uri.AbsoluteUri, variationSettings.SourceLabel.Title);
			using (SPSite sPSite = new SPSite(text))
			{
				using SPWeb sPWeb = sPSite.OpenWeb();
				if (!variationSettings.SourceLabel.IsHierarchyCreated && sPWeb.Url == text)
				{
					pageError.Text = Resources.GetString("VariationLabelsCreateHierarchiesExistingSiteInSourceTargetLocation");
					return;
				}
			}
			lastUnspawnedLabelId = variationSettings.LastUnspawnedLabelId;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite2 = new SPSite(page.Site.Url);
			using SPWeb web = sPSite2.OpenWeb();
			VariationWorkItemHelper.EnqueueCreateHierarchiesWorkItem(sPSite2, lastUnspawnedLabelId);
			CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(sPSite2);
			using (new ThreadCultureScope(cachedVariationSettings.RootWebLocale, cachedVariationSettings.RootWebUICulture))
			{
				IVariationsLog variationsLog = VariationsLogFactory.CreateLogger(Resources.GetString("VariationsCreateHierarchiesBackgroundJobTitle"), LongRunningOperationJob.OperationType.VariationCreateHierarchies, web);
				variationsLog.AddSuccess(Resources.GetFormattedString("CreateVariationHierarchiesJobSubmitted"));
				variationsLog.CloseSiteAndWeb();
			}
		});
		string keyOrValueToEncode = CommonUtilities.ConcatUrls(SPUtility.GetWebLayoutsFolder(page.Site.RootWeb), "VariationLabels.aspx");
		string secondPart = string.Format(CultureInfo.InvariantCulture, SubmitVariationsPage.submitVariationsPageUrl, new object[3]
		{
			SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode),
			SPHttpUtility.UrlKeyValueEncode(SubmitVariationsPage.submitVariationTypeCreateHierarchy),
			SPHttpUtility.UrlKeyValueEncode(string.Empty)
		});
		secondPart = CommonUtilities.ConcatUrls(SPUtility.GetWebLayoutsFolder(page.CurrentPublishingWeb.Web), secondPart);
		SPUtility.Redirect(secondPart, SPRedirectFlags.Default, HttpContext.Current);
	}

	private void HandleCreateVariationHierarchies(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		EnqueueCreateHierarchiesWorkItemAndRedirectToSubmitVariationsPage(this, pageError);
	}

	protected string GetTranslationLanguageStringFromName(string name)
	{
		CommonUtilities.ConfirmNotNullOrEmpty(name, "name");
		int result = 0;
		if (int.TryParse(name, out result))
		{
			return GetTranslationLanguageStringFromLcid(result);
		}
		try
		{
			CultureInfo cultureInfo = new CultureInfo(name);
			result = cultureInfo.LCID;
			return GetTranslationLanguageStringFromLcid(result);
		}
		catch (CultureNotFoundException)
		{
			return Resources.GetString("VariationsInvalidLanguage");
		}
	}

	protected string GetTranslationLanguageStringFromLcid(int lcid)
	{
		string text = string.Empty;
		if (lcid == 0)
		{
			text = Resources.GetString("VariationLabelsListTranslationNotEnabled");
		}
		else
		{
			CultureInfo cultureInfo = new CultureInfo(lcid);
			if (cultureInfo.IsNeutralCulture)
			{
				SPLanguageCollection globalLanguages = SPLanguageSettings.GetGlobalLanguages(SPContext.Current.Site.CompatibilityLevel);
				foreach (SPLanguage item in globalLanguages)
				{
					CultureInfo cultureInfo2 = CultureInfo.GetCultureInfo(item.LCID);
					if (cultureInfo2 != CultureInfo.InvariantCulture && cultureInfo2.Parent.LCID == cultureInfo.LCID)
					{
						text = item.DisplayName;
						break;
					}
				}
			}
			else
			{
				SPLocaleCollection locales = base.Web.RegionalSettings.Locales;
				foreach (SPLocale item2 in locales)
				{
					if (item2.LCID == lcid)
					{
						text = item2.DisplayName;
						break;
					}
				}
			}
			if (string.IsNullOrEmpty(text))
			{
				text = cultureInfo.DisplayName;
			}
		}
		return text;
	}

	protected string GetLabelDisplayHtml(string labelName, string displayName)
	{
		VariationLabel variationLabel = VariationLabel.GetVariationLabel(varSettings, labelName);
		if (variationLabel.IsPendingDeletion)
		{
			return SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting("<i>" + Resources.GetString("VariationDisplayNameForLabelThatsPendingDeletion") + "</i>");
		}
		return SPHttpUtility.HtmlEncode(displayName);
	}

	protected string GetLabelUrl(string labelName)
	{
		VariationLabel variationLabel = VariationLabel.GetVariationLabel(varSettings, labelName);
		if (variationLabel.IsPendingDeletion)
		{
			return string.Empty;
		}
		return variationLabel.TopWebUrl;
	}

	protected static string GetHierarchyCreationModeValue(bool isHierarchyCreated, string hierarchyCreationMode)
	{
		if (isHierarchyCreated)
		{
			return Resources.GetString("VariationLabelsListHierarchyCreationOptionsNotApplicable");
		}
		if (hierarchyCreationMode.CompareTo("Publishing Sites and All Pages") == 0)
		{
			return Resources.GetString("VariationLabelHierarchyCreationModePublishingSitesAndAllPages");
		}
		if (hierarchyCreationMode.CompareTo("Root Sites Only") == 0)
		{
			return Resources.GetString("VariationLabelHierarchyCreationModeRootSitesOnly");
		}
		if (hierarchyCreationMode.CompareTo("Publishing Sites Only") == 0)
		{
			return Resources.GetString("VariationLabelHierarchyCreationModePublishingSitesOnly");
		}
		return Resources.GetString("VariationLabelsListHierarchyCreationOptionsUnknown");
	}
}
