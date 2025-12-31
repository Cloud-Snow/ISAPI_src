using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class NewSiteVariationPage : BasePublishingPage
{
	protected PlaceHolder pageDescription;

	protected Label pageDescriptionError;

	protected DropDownList variationLabel;

	protected TextBox siteUrl;

	protected InputFormCustomValidator siteUrlValidator;

	protected TextBox siteName;

	protected TextBox siteDescription;

	protected Button buttonOkay;

	protected PlaceHolder dropDownListPlaceholder;

	protected PlaceHolder infoNoLabels;

	private string SourceUrl
	{
		get
		{
			return ViewState["Source"] as string;
		}
		set
		{
			ViewState["Source"] = value;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		bool isInVariationSourceHierarchy = base.CurrentPublishingWeb.IsInVariationSourceHierarchy;
		pageDescriptionError.Text = "<br>";
		pageDescriptionError.Visible = false;
		if (Page.IsPostBack)
		{
			return;
		}
		if (base.Request.QueryString != null && !string.IsNullOrEmpty(base.Request.QueryString["Source"]))
		{
			SourceUrl = base.Request.QueryString["Source"];
			CancelUrl = SourceUrl;
		}
		if (isInVariationSourceHierarchy)
		{
			ReadOnlyCollection<VariationLabel> labels = null;
			_ = base.Site.ID;
			_ = base.Web.ID;
			CommonUtilities.RunWithElevatedSiteAndWebEx(base.Site, base.Web, allowUnsafeUpdates: false, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool siteCreated)
			{
				CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(elevatedSite, forceRefresh: true);
				PublishingWeb publishingWeb2 = PublishingWeb.GetPublishingWeb(elevatedWeb);
				if (publishingWeb2.IsVariationTopWeb(cachedVariationSettings, checkStandalone: true))
				{
					labels = cachedVariationSettings.Labels;
				}
				else
				{
					labels = cachedVariationSettings.SpawnedLabels;
				}
			});
			if (labels != null)
			{
				SortedList sortedList = new SortedList(new Comparer(new CultureInfo(Convert.ToInt32(CommonUtilities.GetCurrentUserOrWebCollationLCID(SPContext.Current.Web)))));
				foreach (VariationLabel item in labels)
				{
					PublishingWeb publishingWeb = null;
					try
					{
						if (base.CurrentPublishingWeb.LocationLabel.Title != item.Title)
						{
							publishingWeb = base.CurrentPublishingWeb.GetVariation(item);
							if (publishingWeb == null)
							{
								sortedList.Add(item.Title, item);
							}
						}
					}
					finally
					{
						publishingWeb?.Close();
					}
				}
				foreach (VariationLabel value in sortedList.Values)
				{
					variationLabel.Items.Add(new ListItem(value.Title, value.ItemUniqueId.ToString("N", CultureInfo.InvariantCulture)));
				}
			}
			dropDownListPlaceholder.Visible = variationLabel.Items.Count > 0;
			infoNoLabels.Visible = variationLabel.Items.Count <= 0;
			buttonOkay.Enabled = !infoNoLabels.Visible;
		}
		else
		{
			dropDownListPlaceholder.Visible = false;
			infoNoLabels.Visible = false;
			buttonOkay.Enabled = false;
		}
	}

	protected void ButtonAreaOkayClicked(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		if (!base.IsValid)
		{
			return;
		}
		SPWeb web = base.CurrentPublishingWeb.Web;
		string webUrl = base.CurrentPublishingWeb.Url;
		CommonUtilities.RunWithElevatedSiteAndWebEx(base.CurrentPublishingWeb.Web.Site, base.CurrentPublishingWeb.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite elevatedSite, SPWeb elevatedWeb, bool wasElevated)
		{
			CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(elevatedSite);
			VariationLabel item = cachedVariationSettings.LabelDictionary[variationLabel.SelectedValue];
			List<VariationLabel> list = new List<VariationLabel> { item };
			VariationWorkItemHelper.EnqueueCreateTargetWebWorkItem(elevatedSite, elevatedWeb, VariationJobType.CreateAll, string.Empty, isCreateHierarchies: false, new ReadOnlyCollection<VariationLabel>(list), cachedVariationSettings);
			using (new ThreadCultureScope(cachedVariationSettings.RootWebLocale, cachedVariationSettings.RootWebUICulture))
			{
				IVariationsLog variationsLog = VariationsLogFactory.CreateLogger(Resources.GetString("VariationsCreateSiteBackgroundJobTitle"), LongRunningOperationJob.OperationType.VariationCreateSite, elevatedWeb);
				variationsLog.AddSuccess(Resources.GetFormattedString("CreateVariationSiteJobSubmitted", webUrl));
				variationsLog.CloseSiteAndWeb();
			}
		});
		string secondPart = string.Format(CultureInfo.InvariantCulture, SubmitVariationsPage.submitVariationsPageUrl, new object[3]
		{
			SPHttpUtility.UrlKeyValueEncode(SourceUrl),
			SPHttpUtility.UrlKeyValueEncode(SubmitVariationsPage.submitVariationTypeCreateSite),
			SPHttpUtility.UrlKeyValueEncode(webUrl)
		});
		secondPart = CommonUtilities.ConcatUrls(SPUtility.GetWebLayoutsFolder(web), secondPart);
		SPUtility.Redirect(secondPart, SPRedirectFlags.Default, Context);
	}

	protected void ValidateSiteUrl(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			return;
		}
		e.IsValid = true;
		string targetWebUrl = siteUrl.Text;
		if (!string.IsNullOrEmpty(targetWebUrl))
		{
			Guid siteID = base.Site.ID;
			Guid webID = base.Web.ID;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(siteID);
				using SPWeb web = sPSite.OpenWeb(webID);
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
				CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(sPSite);
				VariationLabel varlabel = cachedVariationSettings.LabelDictionary[variationLabel.SelectedValue];
				PublishingWeb publishingWeb2 = null;
				publishingWeb2 = ((!publishingWeb.IsVariationTopWeb(cachedVariationSettings, checkStandalone: true)) ? publishingWeb.ParentPublishingWeb.GetVariation(varlabel) : publishingWeb.ParentPublishingWeb);
				if (publishingWeb2 == null)
				{
					e.IsValid = false;
					siteUrlValidator.ErrorMessage = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("NewVariationSiteErrorTargetParentWebNotExist", targetWebUrl));
				}
				else
				{
					targetWebUrl = CommonUtilities.ConcatUrls(publishingWeb2.Url, targetWebUrl);
					SPWeb sPWeb = sPSite.OpenWeb(CommonUtilities.GetSiteRelativeUrlFromFullUrl(targetWebUrl));
					if (sPWeb.Exists)
					{
						e.IsValid = false;
						siteUrlValidator.ErrorMessage = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("NewVariationSiteErrorTargetWebAlreadyExist", targetWebUrl));
					}
				}
			});
		}
		else
		{
			e.IsValid = false;
			siteUrlValidator.ErrorMessage = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("NewVariationSiteErrorSiteUrlEmpty"));
		}
	}
}
