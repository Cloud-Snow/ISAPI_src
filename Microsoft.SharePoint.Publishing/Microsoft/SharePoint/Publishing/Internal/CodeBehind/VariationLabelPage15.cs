using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class VariationLabelPage15 : VariationLabelPage
{
	[DataContract]
	internal class JsonVariationLocaleLabel
	{
		[DataMember]
		internal string DisplayName;

		[DataMember]
		internal string LabelName;

		[DataMember]
		internal int Id;
	}

	[DataContract]
	internal class JsonVariationLocaleLabels
	{
		[DataMember]
		internal JsonVariationLocaleLabel[] Labels;
	}

	[DataContract]
	internal class JsonMachineTranslationLanguages
	{
		[DataMember]
		internal int[] Languages;
	}

	protected PeopleEditor ownerPicker;

	protected InputFormSection variationsHomeSection;

	protected Button browseButton;

	protected Label parentUrlLabel;

	protected PlaceHolder infoRootWebReadOnly;

	protected PlaceHolder invalidRootWebUrlWarning;

	protected PlaceHolder invalidRootAreaWarning;

	protected TextBox variationRootWeb;

	protected Label pageUrlLabelPrefix;

	protected Label pageUrlLabelSuffix;

	protected InputFormCustomValidator ownerValidator;

	public static string CurrentWebContext => SPContext.GetContext(HttpContext.Current).Web.ServerRelativeUrl;

	protected override void DisableEditing()
	{
		labelTextBox.Enabled = false;
		languageDropDownList.Enabled = false;
		localeDropDownList.Enabled = false;
		sourceVariationSourceHierarchyCheckBox.Enabled = false;
		sourceVariationWarning.Visible = false;
		variationRootWeb.Enabled = false;
		browseButton.Enabled = false;
	}

	protected void BrowseButtonClick(object sender, EventArgs e)
	{
	}

	protected override void PopulateVersioned(SPListItem labelItem, VariationLabel sourceLabel)
	{
		string empty = string.Empty;
		if (labelItem != null && labelItem.Properties.ContainsKey("LabelOwner"))
		{
			empty = labelItem.Properties["LabelOwner"] as string;
			if (!string.IsNullOrEmpty(empty))
			{
				ownerPicker.CommaSeparatedAccounts = empty;
			}
		}
	}

	protected internal override void OnOkVersioned(SPListItem labelItem)
	{
		if (ownerPicker.IsValid)
		{
			labelItem.Properties["LabelOwner"] = ownerPicker.CommaSeparatedAccounts;
			labelItem["NotificationMode"] = true;
			labelItem["Hierarchy Creation Mode"] = VariationLabel.GetHierarchyCreationStringFromMode(VariationLabel.HierarchyCreation.SitesAndPages);
		}
	}

	protected override void OnInit(EventArgs args)
	{
		base.OnInit(args);
		RegisterClientData(base.Locales, Page);
	}

	internal static void RegisterClientData(SPLocaleCollection locales, Page page)
	{
		JsonVariationLocaleLabels jsonVariationLocaleLabels = new JsonVariationLocaleLabels();
		List<JsonVariationLocaleLabel> list = new List<JsonVariationLocaleLabel>();
		foreach (SPLocale locale in locales)
		{
			CultureInfo cultureInfo = new CultureInfo(locale.LCID);
			list.Add(new JsonVariationLocaleLabel
			{
				DisplayName = locale.DisplayName,
				LabelName = cultureInfo.Name.ToLower(CultureInfo.CurrentUICulture),
				Id = locale.LCID
			});
		}
		jsonVariationLocaleLabels.Labels = list.ToArray();
		jsonVariationLocaleLabels.OutputJson(page, "variationLocaleLabels");
		JsonMachineTranslationLanguages jsonMachineTranslationLanguages = new JsonMachineTranslationLanguages();
		List<int> list2 = new List<int>();
		if (SPContext.Current.SiteFeatures[SmsFeatureIds.Translation] != null)
		{
			IEnumerable<CultureInfo> machineTranslationLanguages = VariationsTranslationFacade.GetMachineTranslationLanguages(SPServiceContext.Current);
			foreach (CultureInfo item in machineTranslationLanguages)
			{
				list2.Add(item.LCID);
			}
		}
		jsonMachineTranslationLanguages.Languages = list2.ToArray();
		jsonMachineTranslationLanguages.OutputJson(page, "machineTranslationLanguages");
	}

	protected override void OnLoad(EventArgs args)
	{
		browseButton.CausesValidation = false;
		browseButton.Attributes.Add("onclick", "return HandleBrowseClick();");
		languageDropDownList.Focus();
		infoRootWebReadOnly.Visible = false;
		invalidRootWebUrlWarning.Visible = false;
		invalidRootAreaWarning.Visible = false;
		base.OnLoad(args);
		if (!Page.IsPostBack)
		{
			parentUrlLabel.Text = SPEncode.HtmlEncode(SPContext.Current.Site.Url);
			pageUrlLabelPrefix.Text = Resources.GetFormattedString("VariationSourceLabelUrlPreviewPrefix", parentUrlLabel.Text + "/");
			if (base.UIMode == PageUIMode.Display || base.UIMode == PageUIMode.Edit)
			{
				CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(base.Site);
				string serverRelativeUrlFromFullUrl = CommonUtilities.GetServerRelativeUrlFromFullUrl(cachedVariationSettings.RootPublishingWebUrl);
				variationRootWeb.Text = SPHttpUtility.HtmlEncode(CommonUtilities.GetSiteRelativeUrlForWeb(serverRelativeUrlFromFullUrl));
			}
			if (base.UIMode == PageUIMode.Display)
			{
				flagControlTextBox.Enabled = false;
				ownerPicker.Enabled = false;
				sourceVariationPublishingTemplateDropDownList.Enabled = false;
			}
		}
	}

	protected override bool createNewRootArea(SPSite currentSite)
	{
		return createNewRootArea(currentSite, variationRootWeb, invalidRootWebUrlWarning, invalidRootAreaWarning);
	}

	internal static bool createNewRootArea(SPSite currentSite, TextBox variationRootWeb, PlaceHolder invalidRootWebUrlWarning, PlaceHolder invalidRootAreaWarning)
	{
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		PublishingWeb publishingWeb = null;
		try
		{
			string empty = string.Empty;
			bool flag = string.IsNullOrEmpty(variationRootWeb.Text);
			if (flag)
			{
				invalidRootWebUrlWarning.Visible = true;
				return false;
			}
			empty = variationRootWeb.Text.Trim().Trim('/');
			string siteCollectionRelativeUrl = empty;
			empty = CommonUtilities.MakeServerRelativeUrl(empty);
			sPSite = new SPSite(SPContext.Current.Site.Url);
			sPWeb = sPSite.OpenWeb(empty);
			Uri uri = null;
			try
			{
				uri = new Uri(sPWeb.Url);
			}
			catch (FileNotFoundException)
			{
				invalidRootWebUrlWarning.Visible = true;
				return false;
			}
			string strB = uri.PathAndQuery.ToUpperInvariant().TrimEnd('/');
			string uriString = CommonUtilities.ConvertToAbsoluteUrl(siteCollectionRelativeUrl, sPSite);
			Uri uri2 = new Uri(uriString);
			string strA = uri2.PathAndQuery.ToUpperInvariant().TrimEnd('/');
			if (string.Compare(strA, strB, StringComparison.OrdinalIgnoreCase) != 0)
			{
				invalidRootWebUrlWarning.Visible = true;
				return false;
			}
			if (!PublishingWeb.IsPublishingWeb(sPWeb))
			{
				invalidRootAreaWarning.Visible = true;
				return false;
			}
			publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(currentSite);
			PublishingWeb rootPublishingWeb = variationSettings.RootPublishingWeb;
			if (flag && rootPublishingWeb != null)
			{
				variationSettings.RootPublishingWeb = null;
			}
			else if (publishingWeb != null)
			{
				variationSettings.RootPublishingWeb = publishingWeb;
			}
		}
		finally
		{
			sPWeb?.Close();
			sPSite?.Close();
		}
		return true;
	}

	protected void ValidateOwner(object sender, ServerValidateEventArgs e)
	{
		ValidateOwner(e, ownerValidator, ownerPicker, base.Site);
	}

	internal static void ValidateOwner(ServerValidateEventArgs e, InputFormCustomValidator ownerValidator, PeopleEditor ownerPicker, SPSite site)
	{
		if (string.IsNullOrEmpty(ownerPicker.CommaSeparatedAccounts))
		{
			return;
		}
		if (e != null)
		{
			e.IsValid = true;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (PickerEntity resolvedEntity in ownerPicker.ResolvedEntities)
		{
			try
			{
				SPUser sPUser = site.RootWeb.AllUsers[resolvedEntity.Key];
				if (sPUser == null)
				{
					stringBuilder.Append(resolvedEntity.DisplayText);
					stringBuilder.Append(';');
				}
			}
			catch (SPException)
			{
				stringBuilder.Append(resolvedEntity.DisplayText);
				stringBuilder.Append(';');
			}
		}
		if (stringBuilder.Length > 0)
		{
			if (e != null)
			{
				e.IsValid = false;
			}
			stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
			ownerValidator.ErrorMessage = string.Format(CultureInfo.CurrentUICulture, HttpContext.GetGlobalResourceObject("cms", "VariationLabel_OwnerNotInSite", CultureInfo.CurrentCulture).ToString(), new object[1] { stringBuilder.ToString() });
		}
	}
}
