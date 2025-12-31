using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Design;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CreateNewHtmlPage : BasePublishingPage
{
	private enum CreationMode
	{
		MasterPage,
		PageLayout
	}

	protected EncodedLiteral pageTitle;

	protected EncodedLiteral pageTitleInTitleArea;

	protected InputFormSection nameSection;

	protected InputFormSection masterPageSection;

	protected InputFormSection associatedContentTypeSection;

	protected InputFormSection associatedCatalogSection;

	protected Label associatedContentTypeSectionDescription;

	protected TextBox nameTextBox;

	protected DropDownListWithDetails masterPageSelectionControl;

	protected DropDownListWithDetails pageLayoutContentTypeSelectionControl;

	protected DropDownListWithDetails catalogSelectionControl;

	protected InputFormRadioButton associatedContentType;

	protected InputFormRadioButton associatedCatalog;

	protected Button buttonCancel;

	private static readonly SPBasePermissions RequiredRightsMask = SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewPages;

	private DropDownListWithDetails.ItemInfo[] pageLayoutContentTypesDataList;

	private string nameWithoutExtension;

	protected CustomValidator masterValidation;

	protected InputFormCustomValidator fileDoesNotExist;

	private CreationMode CurrentCreationMode
	{
		get
		{
			string strA = Page.Request.QueryString["Mode"];
			CreationMode result = CreationMode.MasterPage;
			if (string.Compare(strA, "PL", StringComparison.OrdinalIgnoreCase) == 0)
			{
				result = CreationMode.PageLayout;
			}
			return result;
		}
	}

	protected override SPBasePermissions RightsRequired => RequiredRightsMask;

	private bool ShouldShowCatalogContentTypes
	{
		get
		{
			SPWeb rootWeb = base.Web.Site.RootWeb;
			List<CatalogConnectionSettings> list = (List<CatalogConnectionSettings>)CatalogConnectionManager.ReadFromPropertyBag(rootWeb.AllProperties, rootWeb.Url);
			if (list != null)
			{
				return list.Count > 0;
			}
			return false;
		}
	}

	private SPFile SourceMasterPageFile
	{
		get
		{
			string text = "startermaster.html";
			CultureInfo cultureInfo = new CultureInfo(base.Web.RegionalSettings.ServerLanguage.LCID);
			string strUrl = CommonUtilities.ConcatUrls(base.Web.ServerRelativeUrl, string.Format(CultureInfo.InvariantCulture, "{0}/{1}/{2}", new object[3] { "_catalogs/masterpage", cultureInfo.Name, text }));
			SPFile file = base.Web.GetFile(strUrl);
			if (!file.Exists)
			{
				strUrl = CommonUtilities.ConcatUrls(base.Web.ServerRelativeUrl, string.Format(CultureInfo.InvariantCulture, "{0}/{1}", new object[2] { "_catalogs/masterpage", text }));
				file = base.Web.GetFile(strUrl);
				if (!file.Exists)
				{
					throw new SPException(string.Format(CultureInfo.InvariantCulture, "{0} does not exist.", new object[1] { text }));
				}
			}
			return file;
		}
	}

	private string TargetFolder
	{
		get
		{
			string text = Page.Request.QueryString["RootFolder"];
			if (text == null)
			{
				return CommonUtilities.ConcatUrls(base.Web.ServerRelativeUrl, "_catalogs/masterpage");
			}
			return text;
		}
	}

	private string NameWithoutExtension
	{
		get
		{
			if (nameWithoutExtension == null)
			{
				nameWithoutExtension = nameTextBox.Text.Trim();
				nameWithoutExtension = nameWithoutExtension.Replace(".html", "").Replace(".htm", "").Replace(".aspx", "")
					.Replace(".master", "");
			}
			return nameWithoutExtension;
		}
	}

	private string PathToHtmlPage => CommonUtilities.ConcatUrls(TargetFolder, NameWithoutExtension + ".html");

	private string PathToAspNetMasterPage => CommonUtilities.ConcatUrls(TargetFolder, NameWithoutExtension + ".master");

	private string PathToPageLayout => CommonUtilities.ConcatUrls(TargetFolder, NameWithoutExtension + ".aspx");

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreInit(EventArgs e)
	{
		base.OnPreInit(e);
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		EnsureChildControls();
		if (!Page.IsPostBack)
		{
			LoadValues();
			nameTextBox.Focus();
		}
	}

	private void LoadValues()
	{
		EnsureChildControls();
		if (CurrentCreationMode == CreationMode.PageLayout)
		{
			pageTitle.Text = Resources.GetString("HtmlDesignCreateNewHtmlTitleForPageLayout");
			pageTitleInTitleArea.Text = Resources.GetString("HtmlDesignCreateNewHtmlTitleForPageLayout");
			List<DropDownListWithDetails.ItemInfo> masterPagesDataList = DesignUtilities.GetMasterPagesDataList(base.Site, useAspNetMasterPageUrl: false);
			LoadContentTypes();
			LoadCatalogs();
			masterPageSelectionControl.DataList = masterPagesDataList.ToArray();
			pageLayoutContentTypeSelectionControl.DataList = pageLayoutContentTypesDataList;
			string url = SiteAdminUrls.GetUrl(SiteAdminPages.ManageContentTypes, SPContext.Current.Site);
			StringBuilder stringBuilder = new StringBuilder((string)GetGlobalResourceObject("cms", "createnewhtml_associatedcontenttype_description"));
			bool flag = !base.Site.IsSmallBusinessWebsite();
			if (flag)
			{
				stringBuilder.AppendFormat(CultureInfo.CurrentUICulture, (string)GetGlobalResourceObject("cms", "createnewhtml_associatedcontenttype_description_managecontenttypes"), new object[1] { url });
			}
			if (catalogSelectionControl.DataList == null || catalogSelectionControl.DataList.Length <= 0)
			{
				associatedContentType.Style.Add(HtmlTextWriterStyle.Display, "none");
				associatedCatalog.Visible = false;
			}
			else
			{
				associatedContentTypeSection.Title = (string)GetGlobalResourceObject("cms", "createnewhtml_associatedcontenttypeorcatalog_header");
				stringBuilder.Clear();
				stringBuilder.Append((string)GetGlobalResourceObject("cms", "createnewhtml_associatedcontenttypeorcatalog_description"));
				if (flag)
				{
					stringBuilder.AppendFormat(CultureInfo.CurrentUICulture, (string)GetGlobalResourceObject("cms", "createnewhtml_associatedcontenttypeorcatalog_description_managecontenttypes"), new object[1] { url });
				}
			}
			associatedContentTypeSectionDescription.Text = SPHttpUtility.NoEncode(stringBuilder.ToString());
		}
		else
		{
			pageTitle.Text = Resources.GetString("HtmlDesignCreateNewHtmlTitleForMasterPage");
			pageTitleInTitleArea.Text = Resources.GetString("HtmlDesignCreateNewHtmlTitleForMasterPage");
			masterPageSection.Visible = false;
			associatedContentTypeSection.Visible = false;
		}
		ConfigureCancelButton(buttonCancel);
	}

	private void LoadContentTypes()
	{
		SPWeb rootWeb = base.Web.Site.RootWeb;
		SPContentTypeCollection availableContentTypes = rootWeb.AvailableContentTypes;
		List<DropDownListWithDetails.ItemInfo> list = new List<DropDownListWithDetails.ItemInfo>();
		int num = 0;
		foreach (SPContentType item in availableContentTypes)
		{
			if ((!base.Site.IsSmallBusinessWebsite() && item.Id.IsChildOf(ContentTypeId.Page) && !item.Id.Equals(ContentTypeId.Page) && (!item.Id.IsChildOf(ContentTypeId.SearchBoundPage) || ShouldShowCatalogContentTypes)) || (base.Site.IsSmallBusinessWebsite() && item.Id.IsChildOf(SmallBusinessWebsiteContentTypeId.Page)))
			{
				num = checked(num + 1);
				list.Add(new DropDownListWithDetails.ItemInfo
				{
					Value = item.Id.ToString(),
					Name = item.Name,
					DescriptionHtml = item.Description,
					PreviewImageUrl = CommonUtilities.GetDefaultPageLayoutPreviewImageUrl(base.Site)
				});
			}
		}
		if (num == 0)
		{
			throw new SPException(Resources.GetString("ErrorNoContentTypeToSelect"));
		}
		pageLayoutContentTypesDataList = list.ToArray();
	}

	private void LoadCatalogs()
	{
		SPWeb rootWeb = base.Web.Site.RootWeb;
		List<CatalogConnectionSettings> list = (List<CatalogConnectionSettings>)CatalogConnectionManager.ReadFromPropertyBag(rootWeb.AllProperties, rootWeb.Url);
		if (list == null)
		{
			ULS.SendTraceTag(1352200u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CreateNewHtmlPage: No catalogs were configured for site {0}.", rootWeb.Url);
			return;
		}
		List<DropDownListWithDetails.ItemInfo> list2 = new List<DropDownListWithDetails.ItemInfo>();
		foreach (CatalogConnectionSettings item in list)
		{
			list2.Add(new DropDownListWithDetails.ItemInfo
			{
				Value = item.CatalogUrl,
				Name = item.CatalogName,
				DescriptionHtml = item.CatalogDescription
			});
		}
		catalogSelectionControl.DataList = list2.ToArray();
	}

	protected void ButtonSaveSettings_Click(object sender, EventArgs e)
	{
		ULS.SendTraceTag(894788u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CreateNewHtmlPage.ButtonSaveSettings_Click: start.");
		if (!SPUtility.ValidateFormDigest())
		{
			throw new InvalidOperationException();
		}
		if (Page.IsValid)
		{
			if (CurrentCreationMode == CreationMode.MasterPage)
			{
				CreateHtmlMasterPage();
			}
			else
			{
				CreateHtmlPageLayout();
			}
			if (FinishUrl == null)
			{
				FinishUrl = base.CurrentPublishingWeb.Url;
			}
			ULS.SendTraceTag(894789u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CreateNewHtmlPage.ButtonSaveSettings_Click: end.");
			CloseDialogOrRedirectToFinishUrl(SPRedirectFlags.UseSource);
		}
	}

	protected void ValidateMaster(object sender, ServerValidateEventArgs e)
	{
		string selectedValue = masterPageSelectionControl.SelectedValue;
		SPListItem editableListItem = AssociatedFile.GetEditableListItem(base.Web, selectedValue);
		string text = DesignUtilities.ValidateMasterPageFile(selectedValue, editableListItem);
		if (!string.IsNullOrEmpty(text))
		{
			masterValidation.ErrorMessage = Resources.GetString(text);
			e.IsValid = false;
		}
	}

	protected void ValidateFileDoesNotExist(object sender, ServerValidateEventArgs e)
	{
		if (CurrentCreationMode == CreationMode.MasterPage)
		{
			EnsureFileDoesNotExist(PathToAspNetMasterPage, e);
			return;
		}
		EnsureFileDoesNotExist(PathToPageLayout, e);
		EnsureFileDoesNotExist(PathToHtmlPage, e);
	}

	private void EnsureFileDoesNotExist(string fileUrl, ServerValidateEventArgs e)
	{
		SPFile file = base.Web.GetFile(fileUrl);
		if (file.Exists)
		{
			ULS.SendTraceTag(894790u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "CreateNewHtmlPage: File '{0}' already exists.", fileUrl);
			e.IsValid = false;
			fileDoesNotExist.ErrorMessage = Resources.GetFormattedString("ErrorCreateNewHtmlFileAlreadyExists", fileUrl);
		}
	}

	private void CreateHtmlMasterPage()
	{
		try
		{
			SourceMasterPageFile.CopyTo(PathToHtmlPage);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(894791u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CreateNewHtmlPage: Html Master Page could not be created: '{0}'", ex.ToString());
			throw;
		}
		SPFile file = base.Web.GetFile(PathToHtmlPage);
		SetNewHTMLMasterPageFields(file, ContentTypeId.HtmlMasterPage);
	}

	private static void SetNewHTMLMasterPageFields(SPFile file, SPContentTypeId contentTypeId)
	{
		file.CheckOut();
		SPListItem item = file.Item;
		item[FieldId.ContentTypeId] = contentTypeId.ToString();
		item[FieldId.Associated] = true.ToString();
		DesignUtilities.UnLockFile(item);
		item.Update();
		file.CheckIn(string.Empty);
	}

	private void CreateHtmlPageLayout()
	{
		string selectedValue = masterPageSelectionControl.SelectedValue;
		PageLayoutCreationInformation pageLayoutCreationInformation = new PageLayoutCreationInformation();
		pageLayoutCreationInformation.Web = base.Web;
		pageLayoutCreationInformation.MasterPageUrl = selectedValue;
		pageLayoutCreationInformation.NewPageLayoutEditablePath = PathToHtmlPage;
		pageLayoutCreationInformation.NewPageLayoutNameWithoutExtension = NameWithoutExtension;
		if (!associatedCatalog.Checked || string.IsNullOrEmpty(catalogSelectionControl.SelectedValue))
		{
			string selectedValue2 = pageLayoutContentTypeSelectionControl.SelectedValue;
			pageLayoutCreationInformation.AssociatedContentTypeId = selectedValue2;
			PublishingSite.CreatePageLayout(pageLayoutCreationInformation);
			return;
		}
		SPWeb rootWeb = base.Web.Site.RootWeb;
		List<CatalogConnectionSettings> source = (List<CatalogConnectionSettings>)CatalogConnectionManager.ReadFromPropertyBag(rootWeb.AllProperties, rootWeb.Url);
		CatalogConnectionSettings catalogConnectionSettings = source.Single((CatalogConnectionSettings info) => info.CatalogUrl == catalogSelectionControl.SelectedValue);
		if (catalogConnectionSettings != null)
		{
			pageLayoutCreationInformation.AssociatedContentTypeId = ContentTypeId.SearchBoundPage.ToString();
			pageLayoutCreationInformation.AssociatedCatalog = catalogConnectionSettings;
			PublishingSite.CreatePageLayout(pageLayoutCreationInformation);
		}
	}
}
