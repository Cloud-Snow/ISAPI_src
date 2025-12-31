using System;
using System.Collections;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using System.Xml.Serialization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CreatePagePage : BasePageSettingsPage
{
	internal class RcaTaskContext : LongRunningOperationJob
	{
		private enum RcaPageState
		{
			Started,
			Warnings,
			Error,
			Success
		}

		private const string SrcDocLibQueryStringName = "Source";

		private const string TransformerIdQueryStringName = "TID";

		public Guid transformerId;

		public SPUserToken currentUserToken;

		public SPUrlZone zone;

		public string srcDocLib;

		public string srcFileName;

		public string urlPageList;

		public string targetPageName;

		public string targetPageDesc;

		public string targetPageTitle;

		public string emailRecipients;

		public bool processingSync;

		public bool updateExistingPage;

		public RcaTaskContext(HttpContext c)
		{
			GetParametersFromRequest(c);
		}

		private void GetParametersFromRequest(HttpContext c)
		{
			HttpRequest request = c.Request;
			srcFileName = request.Params["FileName"];
			if (SPUtility.RedirectValidate(request.Params["Source"], c))
			{
				srcDocLib = request.Params["Source"];
			}
			try
			{
				transformerId = new Guid(request.Params["TID"]);
			}
			catch (FormatException)
			{
				transformerId = Guid.Empty;
			}
			catch (ArgumentNullException)
			{
				transformerId = Guid.Empty;
			}
		}

		private void SetPageProperties(PublishingPage rcaPage, string fileUrl)
		{
			rcaPage.Title = targetPageTitle;
			rcaPage.Description = targetPageDesc;
			rcaPage.Update();
		}

		public override void DoWork()
		{
			CmsSecurityUtilities.EnsureEvaluationNotExpired();
			using SPSite sPSite = new SPSite(srcDocLib, currentUserToken);
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPFile file = sPWeb.GetFile(srcFileName);
			PublishingWeb publishingWeb = null;
			RcaPageState rcaPageState = RcaPageState.Started;
			bool flag = false;
			string valueToEncode = string.Empty;
			SPSite pageSite = null;
			SPWeb pageWeb = null;
			PublishingPage publishingPage = null;
			try
			{
				if (updateExistingPage)
				{
					publishingPage = RcaUtilities.GetPreviousRcaPageFromFile(file, currentUserToken, zone, out pageSite, out pageWeb);
				}
				else if (!string.IsNullOrEmpty(urlPageList))
				{
					pageSite = new SPSite(urlPageList, currentUserToken);
					pageWeb = pageSite.OpenWeb();
					publishingWeb = PublishingWeb.GetPublishingWeb(pageWeb);
				}
				else
				{
					publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
				}
				PageConversionPriority priority = ((!processingSync) ? PageConversionPriority.Medium : PageConversionPriority.Immediately);
				if (updateExistingPage)
				{
					try
					{
						publishingPage.ListItem.File.CheckOut();
					}
					catch (SPException ex)
					{
						ULSEvent.eventCmsRcaUpdatePageCheckoutFailed_ss.Send(publishingPage.Uri.AbsoluteUri, ex.ToString());
						throw;
					}
					flag = true;
					bool flag2 = false;
					try
					{
						publishingPage.UpdateContentFromSourceDocument(priority);
						flag2 = true;
					}
					catch (DocumentToPublishingPageConversionException ex2)
					{
						if (ex2.TransformedPage != null)
						{
							flag2 = true;
						}
						throw;
					}
					finally
					{
						if (flag2)
						{
							try
							{
								publishingPage.ListItem.File.CheckIn(Resources.GetFormattedString("UpdatePageFromDocCheckinComment", file.Url), SPCheckinType.MinorCheckIn);
							}
							catch (SPException ex3)
							{
								ULSEvent.eventCmsRcaUpdatePageCheckinFailed_ss.Send(publishingPage.Uri.AbsoluteUri, ex3.ToString());
								throw;
							}
							flag = false;
						}
					}
				}
				else
				{
					bool flag3 = false;
					try
					{
						publishingPage = publishingWeb.AddPublishingPage(targetPageName, file, transformerId, priority);
						flag3 = true;
					}
					catch (DocumentToPublishingPageConversionException ex4)
					{
						if (ex4.TransformedPage != null)
						{
							flag3 = true;
							publishingPage = ex4.TransformedPage;
						}
						throw;
					}
					finally
					{
						if (flag3)
						{
							SetPageProperties(publishingPage, file.Url);
							Guid uniqueId = publishingPage.ListItem.UniqueId;
							string formattedString = Resources.GetFormattedString("CreatePageFromDocCheckinComment", file.Url);
							publishingPage = PublishingPage.Route(publishingPage, formattedString);
							if (publishingPage.ListItem.File.CheckOutType != SPFile.SPCheckOutType.None)
							{
								publishingPage.ListItem.File.CheckIn(formattedString, SPCheckinType.MinorCheckIn);
							}
							if (publishingPage.ListItem.UniqueId != uniqueId)
							{
								CrossSiteIdentifier crossSiteIdentifier = new CrossSiteIdentifier();
								crossSiteIdentifier.InitializeFromPropertiesOfItem(file.Item, "RcaPageId");
								crossSiteIdentifier.ItemId = publishingPage.ListItem.UniqueId;
								RcaUtilities.WriteLinkDataToSourceFile(file, crossSiteIdentifier, file.Item.ParentList.EnableVersioning, publishingPage.Url);
							}
						}
					}
				}
				rcaPageState = RcaPageState.Success;
				base.RedirectWhenFinished = true;
			}
			catch (ArgumentException ex5)
			{
				rcaPageState = RcaPageState.Error;
				base.StatusDescription = SPHttpUtility.HtmlEncode(ex5.Message);
				SetError(ex5);
				ULS.SendTraceTag(913273909u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePage: ArgumentException when attempting to convert page: {0}\nat\n{1}", ex5.Message, ex5.StackTrace);
			}
			catch (SPException ex6)
			{
				rcaPageState = RcaPageState.Error;
				base.StatusDescription = SPHttpUtility.HtmlEncode(ex6.Message);
				SetError(ex6);
				ULS.SendTraceTag(913273910u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePage: SPException when attempting to convert page: {0}\nat\n{1}", ex6.Message, ex6.StackTrace);
			}
			catch (DocumentToPublishingPageConversionException ex7)
			{
				if (!string.IsNullOrEmpty(ex7.TransformWarnings))
				{
					publishingPage = ex7.TransformedPage;
					valueToEncode = ex7.TransformWarnings;
					base.StatusDescription = SPHttpUtility.HtmlEncode(ex7.Message) + "<br />" + SPHttpUtility.NoEncode(ex7.TransformWarnings) + "<br />" + SPHttpUtility.HtmlEncode(Resources.GetString("CreatePageFromDocPartialFailureSuffix"));
					rcaPageState = RcaPageState.Warnings;
				}
				else
				{
					base.StatusDescription = SPHttpUtility.HtmlEncode(ex7.Message);
					rcaPageState = RcaPageState.Error;
				}
				ULS.SendTraceTag(913273911u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePage: DocumentPagificationException when attempting to convert page: {0}\nat\n{1}", ex7.Message, ex7.StackTrace);
			}
			catch (Exception ex8)
			{
				rcaPageState = RcaPageState.Error;
				base.StatusDescription = SPHttpUtility.HtmlEncode(ex8.Message);
				SetError(ex8);
				ULS.SendTraceTag(946235700u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePage: SPException when attempting to convert page: {0}\nat\n{1}", ex8.Message, ex8.StackTrace);
				throw;
			}
			finally
			{
				base.WaitMessage = string.Empty;
				if (publishingPage == null && rcaPageState != RcaPageState.Error)
				{
					ULS.SendTraceTag(946235701u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "CreatePage: no page object yet no error state after conversion -> result of earlier unhandleable exceptions, setting error state");
					rcaPageState = RcaPageState.Error;
					base.StatusDescription = SPHttpUtility.HtmlEncode(Resources.GetString("CreatePageFromDocUnknownFailure"));
				}
				if (flag && publishingPage != null)
				{
					try
					{
						publishingPage.ListItem.File.UndoCheckOut();
					}
					catch (SPException ex9)
					{
						ULS.SendTraceTag(913273913u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePage: ignoring the exception that undoing the page undocheckout threw: {0}\nat\n{1}", ex9.Message, ex9.StackTrace);
					}
					flag = false;
				}
				if (processingSync)
				{
					if (rcaPageState == RcaPageState.Error)
					{
						base.NavigateWhenDoneUrl = srcDocLib;
					}
					else
					{
						base.NavigateWhenDoneUrl = SPHttpUtility.UrlPathDecode(publishingPage.Uri.AbsoluteUri, allowHashParameter: false);
					}
					UpdateStatus();
				}
				if (!string.IsNullOrEmpty(emailRecipients))
				{
					string text = null;
					string text2 = null;
					switch (rcaPageState)
					{
					case RcaPageState.Error:
						text = Resources.GetFormattedString("CreatePageEmailSubjectFailure", file.Name);
						text2 = Resources.GetFormattedString("CreatePageEmailBodyFailure", file.Name, CommonUtilities.MakeClickableHtmlLink(sPWeb, RcaUtilities.GetAbsoluteUrlOfFile(file)), SPHttpUtility.HtmlEncode(base.StatusDescription));
						break;
					case RcaPageState.Warnings:
						text = Resources.GetFormattedString("CreatePageEmailSubjectPartialFailure", file.Name);
						text2 = Resources.GetFormattedString("CreatePageEmailBodyPartialFailure", file.Name, CommonUtilities.MakeClickableHtmlLink(sPWeb, RcaUtilities.GetAbsoluteUrlOfFile(file)), CommonUtilities.MakeClickableHtmlLink(sPWeb, SPHttpUtility.HtmlDecode(publishingPage.Uri.AbsoluteUri)), SPHttpUtility.NoEncode(valueToEncode));
						break;
					case RcaPageState.Success:
						text = Resources.GetFormattedString("CreatePageEmailSubjectSuccess", file.Name);
						text2 = Resources.GetFormattedString("CreatePageEmailBodySuccess", file.Name, CommonUtilities.MakeClickableHtmlLink(sPWeb, RcaUtilities.GetAbsoluteUrlOfFile(file)), CommonUtilities.MakeClickableHtmlLink(sPWeb, SPHttpUtility.HtmlDecode(publishingPage.Uri.AbsoluteUri)));
						break;
					default:
						ULS.SendTraceTag(913273953u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "CreatePage: unexpected state when finished with async processing");
						break;
					}
					if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2) && !CommonUtilities.SendEmail(sPWeb, emailRecipients, text, text2, "text/html"))
					{
						ULS.SendTraceTag(913273954u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "CreatePage: attempting to send completion email failed");
						ULSEvent.eventCmsRcaSendCompletionEmailFailed_sss.Send(string.Empty, text, text2);
					}
					pageWeb?.Close();
					pageSite?.Close();
				}
			}
		}
	}

	private const string NewPageType = "Type";

	private const string GenericPage = "GenericPage";

	private const string VariationsPage = "Variations Page";

	private const string VariationsPageBase = "VariationsPageBase";

	private const string Source = "Source";

	private const string PageFromDocBase = "FileName";

	private const string PageFromDocType = "PageFromDoc";

	private const string PageTypeViewStateStore = "PageType";

	private const string ListQueryParam = "List";

	private const string NameQueryParam = "Name";

	private const string OneClickCreateQueryParam = "OneClickCreate";

	protected InputFormSection updateExistingPageSection;

	protected Label previouslyConvertedPageUrl;

	protected InputFormSection layoutPickerSection;

	protected InputFormSection processingSection;

	protected InputFormSection locationPickerSection;

	protected PlaceHolder locationSelectorControl;

	protected Label locationAdminSelectionLabel;

	protected RadioButton processingSync;

	protected RadioButton processingAsync;

	protected Label processingAdminSelectionLabel;

	protected Button buttonCreatePage;

	protected HtmlInputButton checkSpellingButton;

	protected InputFormSection labelPickerSection;

	protected InputFormSection resourceSection;

	protected Literal pageTitle;

	protected Literal pageTitleinTitlePage;

	protected Literal pageDescriptionError;

	protected RadioButton referenceRadioButton;

	protected RadioButton copyRadioButton;

	protected DropDownList labelDropDownList;

	protected CheckBox processingSendMail;

	protected PeopleEditor emailPicker;

	protected Literal manageConverterSettingsTunnelLinkLabel;

	protected CheckBox updatePreviouslyConvertedPage;

	protected Label rcaOverwriteWarning;

	protected DocumentLibraryFileExistValidator pageExistsValidator;

	protected DelegateValidationControl layoutValidation;

	protected DelegateValidationControl pageToUpdateNotCheckedOutValidator;

	protected DelegateValidationControl targetLocationHasPagesListValidator;

	protected PageError pageErrorControl;

	protected RadioButton recursiveUrl;

	protected RadioButton overrideUrl;

	protected string allowSpacesInNewPageName = "false";

	public static readonly SPBasePermissions RequiredRightsMask = SPBasePermissions.AddListItems;

	private RcaTaskContext rcaContext;

	private PublishingPage previousRcaPage;

	private SPSite rcaSite;

	private SPWeb rcaWeb;

	private SPDocumentLibrary rcaPageLib;

	private Control locationConfigControl;

	private LocationSelectorControl typedLocationConfigControl;

	private SPContentTypeId selectedContentTypeId;

	public SPDocumentLibrary PagesLibrary
	{
		get
		{
			SPDocumentLibrary sPDocumentLibrary = null;
			try
			{
				return (SPDocumentLibrary)base.CurrentPublishingWeb.PagesList;
			}
			catch (InvalidPublishingWebException)
			{
				if (PageType == "PageFromDoc")
				{
					return rcaPageLib;
				}
				throw;
			}
		}
	}

	public static string CurrentContext => SPHttpUtility.EcmaScriptStringLiteralEncode(SPContext.Current.Site.ServerRelativeUrl);

	internal string PageType
	{
		get
		{
			if (base.Request.QueryString != null && base.Request.QueryString["VariationsPageBase"] != null)
			{
				ViewState["PageType"] = "Variations Page";
			}
			else if (base.Request.QueryString != null && base.Request.QueryString["FileName"] != null)
			{
				ViewState["PageType"] = "PageFromDoc";
			}
			else if (ViewState["PageType"] == null)
			{
				ViewState["PageType"] = "GenericPage";
			}
			return ViewState["PageType"] as string;
		}
	}

	internal string PivotPageID
	{
		get
		{
			return ViewState["SourcePage"] as string;
		}
		set
		{
			ViewState["SourcePage"] = value;
		}
	}

	internal string UrlToRedirect
	{
		set
		{
			ViewState["RedirectPage"] = value;
		}
	}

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

	protected override SPBasePermissions RightsRequired => RequiredRightsMask;

	public CreatePagePage()
	{
		base.RightsCheckMode = RightsCheckModes.None;
	}

	public override void Validate()
	{
		if (rcaPageLib != null)
		{
			pageExistsValidator.DocumentLibrary = rcaPageLib;
		}
		if (PageType == "Variations Page")
		{
			string siteUrl = base.Site.Url;
			bool setValidatorDocLib = false;
			VariationLabel targetLabel = null;
			ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(PivotPageID);
			PublishingPage publishingPage = new PublishingPage(objectSerializer.ListItem);
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite site = new SPSite(siteUrl);
				using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(site);
				targetLabel = VariationLabel.GetVariationLabel(variationSettings, labelDropDownList.SelectedValue);
				if (targetLabel == null)
				{
					pageExistsValidator.Enabled = false;
				}
				else
				{
					setValidatorDocLib = true;
				}
			});
			if (setValidatorDocLib)
			{
				PublishingWeb publishingWeb = null;
				try
				{
					publishingWeb = publishingPage.PublishingWeb.GetVariation(targetLabel);
					pageExistsValidator.DocumentLibrary = publishingWeb.PagesList as SPDocumentLibrary;
				}
				finally
				{
					publishingWeb?.Close();
				}
			}
		}
		if (PageType != "PageFromDoc")
		{
			string text = parentUrlLabel.Text;
			int num = text.IndexOf("/", StringComparison.Ordinal);
			if (num >= 0 && num < text.Length)
			{
				text = text.Substring(num);
				pageExistsValidator.FolderUrlPart = text;
			}
		}
		base.Validate();
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		ConfigureCreatedPageType();
		if (PageType != "PageFromDoc")
		{
			base.PageTarget = base.CurrentPublishingWeb.PagesList;
		}
		else if (rcaWeb != null)
		{
			base.PageTarget = rcaWeb;
		}
		CheckRights();
		NameValueCollection queryString = base.Request.QueryString;
		if (PageType == "GenericPage" && base.CurrentPublishingWeb.Web.UIVersion >= 4 && queryString.Get("IsDlg") != null)
		{
			SPUtility.Redirect(SPUtility.GetWebLayoutsFolder(base.CurrentPublishingWeb.Web) + "CreatePublishingPageDialog.aspx", SPRedirectFlags.Default, HttpContext.Current, CommonUtilities.CurrentUri.Query);
		}
		if (!Page.IsPostBack)
		{
			string urlKeyValue = CommonUtilities.GetUrlKeyValue(CommonUtilities.CurrentUri.ToString(), "LayoutName");
			if (!string.IsNullOrEmpty(urlKeyValue))
			{
				PreSelectLayoutFile(urlKeyValue);
			}
			else
			{
				string urlKeyValue2 = CommonUtilities.GetUrlKeyValue(CommonUtilities.CurrentUri.ToString(), "ContentTypeId");
				if (!string.IsNullOrEmpty(urlKeyValue2))
				{
					PreSelectLayoutBasedOnContentType(urlKeyValue2);
				}
			}
			if (base.Request.QueryString != null && !string.IsNullOrEmpty(base.Request.QueryString["Source"]))
			{
				SourceUrl = base.Request.QueryString["Source"];
			}
		}
		SPWeb contextualWeb = ConsoleUtilities.ContextualWeb;
		string url = contextualWeb.Url;
		string text = SPHttpUtility.EcmaScriptStringLiteralEncode(CommonUtilities.ConcatUrls(url, "/_vti_bin/SpellCheck.asmx"));
		string text2 = SPHttpUtility.EcmaScriptStringLiteralEncode(SPUtility.GetWebLayoutsFolder(contextualWeb) + "SpellChecker.aspx");
		checkSpellingButton.Attributes.Add("onclick", "SpellCheckEntirePageWithExplicitLanguage('" + text + "', '" + text2 + "', false, " + SpellerLanguages.Default + ");");
		urlNameTextBox.Attributes.Add("excludeFromSpellCheck", "true");
		allowSpacesInNewPageName = base.CurrentPublishingWeb.GetBooleanProperty("__AllowSpacesInNewPageName", defaultValue: false).ToString().ToLowerInvariant();
	}

	protected override void OnUnload(EventArgs e)
	{
		if (rcaWeb != null)
		{
			rcaWeb.Close();
		}
		if (rcaSite != null)
		{
			rcaSite.Close();
		}
		base.OnUnload(e);
	}

	private void ConfigureCreatedPageType()
	{
		updateExistingPageSection.Visible = false;
		switch (PageType)
		{
		case "Variations Page":
			ConfigureVariationsPage();
			break;
		case "PageFromDoc":
			ConfigurePageFromDocPage();
			break;
		default:
			ConfigureNewPage();
			break;
		}
	}

	private void ConfigureNewPage()
	{
		pageTitle.Text = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewPageTitle"));
		pageTitleinTitlePage.Text = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewPageTitle"));
		labelPickerSection.Visible = false;
		resourceSection.Visible = false;
		locationPickerSection.Visible = false;
		processingSection.Visible = false;
		if (base.IsPostBack)
		{
			layoutValidation.ValidationCallback = LayoutValidationCallback;
		}
		if (base.Request.QueryString != null && !string.IsNullOrEmpty(base.Request.QueryString["Source"]))
		{
			SourceUrl = base.Request.QueryString["Source"];
			CancelUrl = SourceUrl;
		}
	}

	private void ConfigureVariationsPage()
	{
		if (Page.IsPostBack)
		{
			layoutValidation.ValidationCallback = LayoutValidationCallback;
			return;
		}
		ShowNewPageVariationUI();
		bool parentPeerAvailable = false;
		int availableLabelCount = 0;
		if (base.CurrentPublishingWeb.IsInVariationSourceHierarchy)
		{
			SetParentUrlLabel();
			labelDropDownList.Items.Clear();
			string siteUrl = base.Site.Url;
			SPSecurity.RunWithElevatedPrivileges(checked(delegate
			{
				using SPSite site = new SPSite(siteUrl);
				using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(site);
				ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(PivotPageID);
				PublishingPage publishingPage = new PublishingPage(objectSerializer.ListItem);
				PublishingWeb publishingWeb = null;
				PublishingPage publishingPage2 = null;
				foreach (VariationLabel spawnedLabel in variationSettings.SpawnedLabels)
				{
					if (spawnedLabel.Title != variationSettings.SourceLabel.Title)
					{
						try
						{
							publishingWeb = publishingPage.PublishingWeb.GetVariation(spawnedLabel);
							if (publishingWeb != null)
							{
								parentPeerAvailable = true;
								publishingPage2 = publishingPage.GetVariation(spawnedLabel);
								if (publishingPage2 == null)
								{
									labelDropDownList.Items.Add(new ListItem(spawnedLabel.Title, spawnedLabel.Title));
									availableLabelCount++;
								}
							}
						}
						finally
						{
							if (publishingWeb != null)
							{
								publishingWeb.Close();
								publishingWeb = null;
							}
							if (publishingPage2 != null)
							{
								publishingPage2.ListItem.Web.Close();
								publishingPage2 = null;
							}
						}
					}
				}
			}));
		}
		else
		{
			pageDescriptionError.Text = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewVariationsPageNotInSourceHierarchyError"));
			DisableNewPageVariationUI();
		}
		if (availableLabelCount == 0)
		{
			if (!parentPeerAvailable)
			{
				pageDescriptionError.Text = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewVariationsPageNoParentPeerError"));
			}
			else
			{
				pageDescriptionError.Text = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewVariationsPageNoUnspawnedVariationsError"));
			}
			DisableNewPageVariationUI();
		}
	}

	private void ShowNewPageVariationUI()
	{
		pageTitle.Text = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewVariationsPageTitle"));
		pageTitleinTitlePage.Text = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewVariationsPageTitle"));
		labelPickerSection.Visible = true;
		locationPickerSection.Visible = false;
		processingSection.Visible = false;
		resourceSection.Visible = false;
	}

	private void DisableNewPageVariationUI()
	{
		urlNameTextBox.Enabled = false;
		titleTextBox.Enabled = false;
		descriptionTextBox.Enabled = false;
		labelDropDownList.Enabled = false;
		referenceRadioButton.Enabled = false;
		copyRadioButton.Enabled = false;
		buttonCreatePage.Enabled = false;
	}

	private void ParsePivotAndSourceFromQueryString()
	{
		if (base.Request.QueryString != null)
		{
			if (PageType == "Variations Page")
			{
				PivotPageID = SPHttpUtility.UrlKeyValueDecode(base.Request.QueryString["VariationsPageBase"]);
			}
			if (base.Request.QueryString["Source"] != null)
			{
				UrlToRedirect = SPHttpUtility.UrlKeyValueDecode(base.Request.QueryString["Source"]);
			}
			CommonUtilities.ConfirmNotNullOrEmptyString(PivotPageID, "Pivot Page for Variations Page");
		}
	}

	private void ConfigurePageFromDocPage()
	{
		pageTitle.Text = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewPageFromDocTitle"));
		pageTitleinTitlePage.Text = SPHttpUtility.HtmlEncode(Resources.GetString("CreateNewPageFromDocTitle"));
		labelPickerSection.Visible = false;
		layoutPickerSection.Visible = false;
		resourceSection.Visible = false;
		locationPickerSection.Visible = true;
		processingSection.Visible = true;
		RcaTaskContext rcaTaskContext = new RcaTaskContext(Context);
		CancelUrl = SPHttpUtility.UrlPathDecode(rcaTaskContext.srcDocLib, allowHashParameter: false);
		using SPSite sPSite = new SPSite(rcaTaskContext.srcDocLib);
		using SPWeb sPWeb = sPSite.OpenWeb();
		SPFile file = sPWeb.GetFile(rcaTaskContext.srcFileName);
		SPContentType contentTypeTemplateFromFile = RcaUtilities.GetContentTypeTemplateFromFile(file, sPWeb);
		RcaContentTypeProperties effectiveRcaProperties = RcaUtilities.GetEffectiveRcaProperties(contentTypeTemplateFromFile, rcaTaskContext.transformerId);
		previousRcaPage = RcaUtilities.GetPreviousRcaPageFromFile(file, null, SPContext.Current.Site.Zone, out rcaSite, out rcaWeb);
		if (previousRcaPage != null)
		{
			updateExistingPageSection.Visible = true;
			updatePreviouslyConvertedPage.Attributes.Add("onclick", "javascript:UpdatePreviouslyCreatedPageOnClick(this, false);");
			if (RcaUtilities.GetPagificationState(previousRcaPage.ListItem) == RcaUtilities.PagificationState.HandEdited)
			{
				rcaOverwriteWarning.CssClass = "ms-alerttext";
				rcaOverwriteWarning.Text = SPHttpUtility.NoEncode(Resources.GetString("CreatePageRcaOverwriteWarningLabel"));
			}
			if (!base.IsPostBack)
			{
				string fileNameWithoutExtension = previousRcaPage.Uri.Segments[checked(previousRcaPage.Uri.Segments.Length - 1)];
				CommonUtilities.GetFileNameWithOutExtension(fileNameWithoutExtension, ".aspx", out fileNameWithoutExtension);
				urlNameTextBox.Text = SPHttpUtility.UrlPathDecode(fileNameWithoutExtension, allowHashParameter: false);
				updatePreviouslyConvertedPage.Checked = true;
				titleTextBox.Text = previousRcaPage.Title;
				descriptionTextBox.Text = previousRcaPage.Description;
			}
			else
			{
				pageExistsValidator.Enabled = !updatePreviouslyConvertedPage.Checked;
				if (!updatePreviouslyConvertedPage.Checked)
				{
					previousRcaPage = null;
					rcaWeb.Close();
					rcaSite.Close();
					rcaWeb = null;
					rcaSite = null;
				}
			}
		}
		else if (!base.IsPostBack)
		{
			int num = file.Name.LastIndexOf(".", StringComparison.Ordinal);
			if (num > 0)
			{
				urlNameTextBox.Text = SPHttpUtility.UrlPathDecode(file.Name.Substring(0, num), allowHashParameter: false);
			}
			else
			{
				urlNameTextBox.Text = SPHttpUtility.UrlPathDecode(file.Name, allowHashParameter: false);
			}
			titleTextBox.Text = file.Title;
		}
		selectedContentTypeId = contentTypeTemplateFromFile.Id;
		if (!effectiveRcaProperties.AllowChangeProcessingSetting)
		{
			processingSync.Visible = false;
			processingAsync.Visible = false;
			if (effectiveRcaProperties.CreatePagesSynchronously)
			{
				processingAdminSelectionLabel.Text = SPHttpUtility.HtmlEncode(Resources.GetString("PageFromDocAdminSelectedSync"));
			}
			else
			{
				processingAdminSelectionLabel.Text = SPHttpUtility.HtmlEncode(Resources.GetString("PageFromDocAdminSelectedAsync"));
			}
		}
		if (!base.IsPostBack)
		{
			processingSync.Checked = effectiveRcaProperties.CreatePagesSynchronously;
			processingAsync.Checked = !effectiveRcaProperties.CreatePagesSynchronously;
		}
		locationConfigControl = LoadControl(LocationSelectorControl.LocationSelectorUrl);
		typedLocationConfigControl = locationConfigControl as LocationSelectorControl;
		if (typedLocationConfigControl != null)
		{
			locationSelectorControl.Controls.Add(locationConfigControl);
			typedLocationConfigControl.ConfigureLocation = !effectiveRcaProperties.CreateInSiteWithSourceDocument;
			typedLocationConfigControl.Visible = effectiveRcaProperties.AllowChangeCreationLocation;
			string empty = string.Empty;
			empty = ((!effectiveRcaProperties.CreateInSiteWithSourceDocument && !string.IsNullOrEmpty(effectiveRcaProperties.PageCreationCustomPath)) ? effectiveRcaProperties.PageCreationCustomPath : base.Web.Url);
			if (!base.IsPostBack)
			{
				typedLocationConfigControl.DefaultPageCreationLocation = empty;
				typedLocationConfigControl.ConfiguredPageCreationLocation = empty;
			}
			else if (updatePreviouslyConvertedPage.Checked)
			{
				rcaPageLib = (SPDocumentLibrary)previousRcaPage.PublishingWeb.PagesList;
			}
			else
			{
				string configuredPageCreationLocation = typedLocationConfigControl.ConfiguredPageCreationLocation;
				if (string.CompareOrdinal(empty, configuredPageCreationLocation) != 0)
				{
					rcaSite = new SPSite(configuredPageCreationLocation, base.Web.CurrentUser.UserToken);
					rcaWeb = rcaSite.OpenWeb();
					if (rcaWeb.Features[FeatureIds.Publishing] != null)
					{
						PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(rcaWeb);
						rcaPageLib = (SPDocumentLibrary)publishingWeb.PagesList;
					}
				}
				else if (base.Web.Features[FeatureIds.Publishing] != null)
				{
					rcaPageLib = (SPDocumentLibrary)base.CurrentPublishingWeb.PagesList;
				}
			}
		}
		else
		{
			ULS.SendTraceTag(926431606u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePage: can't load location selector control");
		}
		if (!effectiveRcaProperties.AllowChangeCreationLocation)
		{
			if (effectiveRcaProperties.CreateInSiteWithSourceDocument)
			{
				locationAdminSelectionLabel.Text = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("PageFromDocAdminSelectedLocation", base.CurrentPublishingWeb.Url));
			}
			else
			{
				locationAdminSelectionLabel.Text = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("PageFromDocAdminSelectedLocation", effectiveRcaProperties.PageCreationCustomPath));
			}
		}
		if (base.Web.Site.RootWeb.DoesUserHavePermissions(SPBasePermissions.ManageLists | SPBasePermissions.AddAndCustomizePages))
		{
			string format = Resources.GetString("CreatePageLinkConverterMgmt");
			string text = string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}/ConverterSettings.aspx?{1}&{2}&{3}\" title=\"{4}\" ID=\"manageConverterSettingsTunnelLink\" >", SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(SPUtility.GetWebLayoutsFolder(base.Web), allowHashParameter: false)), SPHttpUtility.UrlKeyValueEncode("ctype", selectedContentTypeId.ToString()), SPHttpUtility.UrlKeyValueEncode("Converter", rcaTaskContext.transformerId.ToString()), SPHttpUtility.UrlKeyValueEncode("Source", base.CurrentRequestUrlAndQuery), SPHttpUtility.HtmlEncode(Resources.GetString("ConfigureLinkTitle")));
			manageConverterSettingsTunnelLinkLabel.Text = SPHttpUtility.NoEncode(string.Format(CultureInfo.InvariantCulture, format, new object[2] { text, "</a>" }));
		}
		if (base.Web.Site.WebApplication.OutboundMailServiceInstance == null)
		{
			processingSendMail.Enabled = false;
			emailPicker.Enabled = false;
		}
		if (previousRcaPage != null)
		{
			if (base.IsPostBack)
			{
				pageToUpdateNotCheckedOutValidator.ValidationCallback = PageToUpdateNotCheckedOutValidationCallback;
			}
			previouslyConvertedPageUrl.Text = SPHttpUtility.NoEncode(string.Format(CultureInfo.InvariantCulture, "<a href=\"{0}\">{1}</a>", new object[2]
			{
				SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode(previousRcaPage.Uri.AbsoluteUri)),
				SPHttpUtility.HtmlEncode(SPHttpUtility.UrlPathDecode(previousRcaPage.Uri.AbsoluteUri, allowHashParameter: false))
			}));
		}
		if (base.IsPostBack)
		{
			targetLocationHasPagesListValidator.ValidationCallback = TargetLocationHasPagesListValidationCallback;
		}
		if (!string.IsNullOrEmpty(effectiveRcaProperties.ConverterSpecificSettings))
		{
			return;
		}
		SPDocumentConverterCollection documentConverters = SPContext.Current.Site.WebApplication.DocumentConverters;
		SPDocumentConverter converter = documentConverters.GetConverter(rcaTaskContext.transformerId);
		if (!(converter != null) || string.IsNullOrEmpty(converter.ConverterSpecificSettingsUI) || !(LoadControl(converter.ConverterSpecificSettingsUI) is IDocumentConverterControl documentConverterControl))
		{
			return;
		}
		documentConverterControl.ContentType = contentTypeTemplateFromFile;
		if (documentConverterControl.RequiresConfiguration)
		{
			pageErrorControl.ErrorText = Resources.GetString("CreatePageConverterRequiresConfiguration");
			buttonCreatePage.Enabled = false;
			return;
		}
		effectiveRcaProperties.ConverterSpecificSettings = documentConverterControl.ConverterSettings;
		if (!string.IsNullOrEmpty(effectiveRcaProperties.ConverterSpecificSettings))
		{
			try
			{
				effectiveRcaProperties.Update();
				return;
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(913273905u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePage: writing defaults from the converter control back to the content type failed with {0}", ex);
				return;
			}
		}
	}

	private void PreSelectLayoutFile(string layoutName)
	{
		PageLayout[] availableLayouts = GetAvailableLayouts();
		PageLayout pageLayout = null;
		if (availableLayouts.Length <= 0)
		{
			return;
		}
		PageLayout[] array = availableLayouts;
		foreach (PageLayout pageLayout2 in array)
		{
			if (pageLayout2.Name.Contains(layoutName))
			{
				pageLayout = pageLayout2;
				break;
			}
		}
		if (pageLayout != null)
		{
			SetCurrentLayoutInUI(pageLayout);
		}
	}

	private void PreSelectLayoutBasedOnContentType(string contentTypeIdStr)
	{
		if (string.IsNullOrEmpty(contentTypeIdStr))
		{
			return;
		}
		SPContentTypeId id;
		try
		{
			id = new SPContentTypeId(contentTypeIdStr);
		}
		catch (ArgumentException)
		{
			SetDefaultPageLayoutInUI();
			return;
		}
		PageLayout[] availableLayouts = GetAvailableLayouts();
		if (availableLayouts == null)
		{
			return;
		}
		for (int i = 0; i < availableLayouts.Length; i = checked(i + 1))
		{
			if (availableLayouts[i].AssociatedContentTypeId.CompareTo(id) == 0 || availableLayouts[i].AssociatedContentTypeId.CompareTo(id.Parent) == 0)
			{
				SetCurrentLayoutInUI(availableLayouts[i]);
				return;
			}
		}
		SetDefaultPageLayoutInUI();
	}

	private void SetDefaultPageLayoutInUI()
	{
		PageLayout defaultPageLayout = base.CurrentPublishingWeb.DefaultPageLayout;
		if (defaultPageLayout != null)
		{
			SetCurrentLayoutInUI(defaultPageLayout);
		}
	}

	private void LayoutValidationCallback(DelegateValidationControl validationControl)
	{
		PageLayout currentlySelectedLayout = GetCurrentlySelectedLayout();
		if (currentlySelectedLayout == null)
		{
			validationControl.IsValid = false;
			validationControl.ErrorMessage = Resources.GetString("ErrorInvalidPageLayout");
		}
	}

	private void PageToUpdateNotCheckedOutValidationCallback(DelegateValidationControl validationControl)
	{
		if (updatePreviouslyConvertedPage.Checked)
		{
			SPFile file = previousRcaPage.ListItem.File;
			if (file.CheckOutType != SPFile.SPCheckOutType.None)
			{
				validationControl.IsValid = false;
				validationControl.ErrorMessage = Resources.GetFormattedString("ErrorPageToUpdateIsCheckedOutBy", CommonUtilities.GetCheckoutUserName(file));
			}
		}
	}

	private void TargetLocationHasPagesListValidationCallback(DelegateValidationControl validationControl)
	{
		if (rcaPageLib == null)
		{
			validationControl.IsValid = false;
			validationControl.ErrorMessage = Resources.GetFormattedString("ErrorTargetLocationHasNoPagesList");
		}
	}

	private void CreateStandardPage(string pageName)
	{
		PageLayout currentlySelectedLayout = GetCurrentlySelectedLayout();
		if (PageType == "GenericPage")
		{
			pageName = PublishingPage.GetUniquePageName(pageName, tryNakedToken: true, base.CurrentPublishingWeb);
			string folderUrl = base.Request.QueryString.Get("RootFolder");
			NewPageItemSave(pageName, currentlySelectedLayout, folderUrl);
		}
		else if (PageType == "Variations Page")
		{
			NewVariationsPageSave(titleTextBox.Text.Trim(), descriptionTextBox.Text.Trim(), currentlySelectedLayout, labelDropDownList.SelectedValue, base.PageName);
		}
	}

	private void CreatePageFromDocument(string pageName)
	{
		rcaContext = new RcaTaskContext(Context);
		rcaContext.zone = SPContext.Current.Site.Zone;
		if (locationSelectorControl.Controls.Count > 0 && typedLocationConfigControl != null && string.CompareOrdinal(typedLocationConfigControl.ConfiguredPageCreationLocation, base.Web.Url) != 0)
		{
			rcaContext.urlPageList = typedLocationConfigControl.ConfiguredPageCreationLocation;
		}
		rcaContext.targetPageName = pageName;
		rcaContext.targetPageTitle = titleTextBox.Text.Trim();
		rcaContext.targetPageDesc = descriptionTextBox.Text.Trim();
		rcaContext.processingSync = processingSync.Checked;
		emailPicker.Validate();
		StringBuilder stringBuilder = new StringBuilder();
		foreach (PickerEntity resolvedEntity in emailPicker.ResolvedEntities)
		{
			if (stringBuilder.Length != 0)
			{
				stringBuilder.Append(";");
			}
			stringBuilder.Append((string)resolvedEntity.EntityData["Email"]);
		}
		rcaContext.emailRecipients = stringBuilder.ToString();
		rcaContext.currentUserToken = base.Web.CurrentUser.UserToken;
		rcaContext.updateExistingPage = updatePreviouslyConvertedPage.Checked;
		if (processingSync.Checked)
		{
			rcaContext.RedirectWhenFinished = false;
			rcaContext.UserCanCancel = false;
			rcaContext.TotalOperationsToBePerformed = 0;
			rcaContext.OperationsPerformed = 0;
			rcaContext.MillisecondsToWaitForFinish = 1000;
			rcaContext.WaitMessage = Resources.GetString("CreatePageFromDocWaitMessage");
			rcaContext.Title = Resources.GetString("LroRcaCreate");
			string url = rcaContext.Start(SPContext.Current.Web);
			SPUtility.Redirect(url, SPRedirectFlags.Default, HttpContext.Current);
		}
		else
		{
			FinishUrl = rcaContext.srcDocLib;
			rcaContext.Title = Resources.GetString("LroRcaCreate");
			rcaContext.Start(SPContext.Current.Web);
			RedirectToFinishUrl();
		}
	}

	protected void ButtonCreatePage_Click(object sender, EventArgs e)
	{
		ULS.SendTraceTag(3539555u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Page creation #IsValid:{0},PageType:{1}", base.IsValid, PageType);
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		if (base.IsValid)
		{
			string pageName = base.PageName;
			if (PageType != "PageFromDoc")
			{
				CreateStandardPage(pageName);
			}
			else
			{
				CreatePageFromDocument(pageName);
			}
		}
	}

	internal override void LoadValues()
	{
		switch (PageType)
		{
		case "GenericPage":
			base.LoadValues();
			break;
		case "Variations Page":
			if (!base.IsPostBack)
			{
				ParsePivotAndSourceFromQueryString();
			}
			SetParentUrlLabel();
			PopulateLayoutsForBuddyPages(null);
			break;
		}
	}

	internal override PageLayout[] GetAvailableLayouts()
	{
		ArrayList arrayList = new ArrayList(10);
		if (PageType == "Variations Page")
		{
			ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(PivotPageID);
			PublishingPage publishingPage = new PublishingPage(objectSerializer.ListItem);
			SPContentType associatedContentType = publishingPage.Layout.AssociatedContentType;
			PublishingSite publishingSite = new PublishingSite(publishingPage.PublishingWeb.Web.Site);
			PageLayoutCollection pageLayouts = publishingSite.GetPageLayouts(associatedContentType, excludeObsolete: true);
			foreach (PageLayout item in pageLayouts)
			{
				string textFieldValue = CommonUtilities.GetTextFieldValue(item.ListItem, FieldId.AssociatedVariations);
				string[] array = textFieldValue.Split(',');
				string[] array2 = array;
				foreach (string text in array2)
				{
					if (string.Compare(text.Trim(), labelDropDownList.SelectedValue, StringComparison.OrdinalIgnoreCase) == 0)
					{
						arrayList.Add(item);
					}
				}
			}
			PageLayout[] array3 = new PageLayout[arrayList.Count];
			int num = 0;
			foreach (PageLayout item2 in arrayList)
			{
				array3[num] = item2;
				num = checked(num + 1);
			}
			if (arrayList.Count == 0)
			{
				layoutPickerSection.Visible = false;
			}
			return array3;
		}
		return base.CurrentPublishingWeb.GetAvailablePageLayouts();
	}

	private PublishingPage NewPageItemSave(string pageName, PageLayout pageLayout, string folderUrl, bool redirect = true)
	{
		PublishingWeb currentPublishingWeb = base.CurrentPublishingWeb;
		PublishingPage publishingPage = null;
		try
		{
			if (string.IsNullOrEmpty(pageName) && pageLayout == null && string.IsNullOrEmpty(folderUrl))
			{
				publishingPage = currentPublishingWeb.AddPublishingPage();
			}
			else if (!string.IsNullOrEmpty(pageName))
			{
				if (!pageName.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase))
				{
					pageName += ".aspx";
				}
				if (string.IsNullOrEmpty(folderUrl))
				{
					publishingPage = currentPublishingWeb.AddPublishingPage(pageName, pageLayout);
				}
				else
				{
					SPFolder sPFolder = null;
					string url = CommonUtilities.ConcatUrls(folderUrl, pageName);
					SPUtility.CreateParentFoldersForFile(currentPublishingWeb.PagesList, url, createAsListItem: false);
					sPFolder = currentPublishingWeb.Web.GetFolder(folderUrl);
					publishingPage = currentPublishingWeb.AddPublishingPage(pageName, pageLayout, sPFolder);
				}
			}
			if (publishingPage != null)
			{
				SetBasePageProperties(publishingPage);
				publishingPage.Update();
			}
		}
		catch (SPException exception)
		{
			if (!BasePageSettingsPage.HandlePageNameExceptions(exception))
			{
				HandleUnexpectedException(publishingPage, exception);
			}
		}
		if (redirect)
		{
			FinishUrl = ConsoleUtilities.DesignModeUrl(publishingPage.ListItem.File.ServerRelativeUrl);
			RedirectToFinishUrl();
		}
		return publishingPage;
	}

	private void NewVariationsPageSave(string title, string description, PageLayout pageLayout, string variationLabel, string destPageName)
	{
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(PivotPageID);
		PublishingPage pivotPage = new PublishingPage(objectSerializer.ListItem);
		string sourcePageUrl = CommonUtilities.ConcatUrls(base.CurrentPublishingWeb.Url, pivotPage.Url);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(pivotPage.PublishingWeb.Web.Url);
			using SPWeb sPWeb = sPSite.OpenWeb();
			PropagatePagesPayLoadItem o = new PropagatePagesPayLoadItem
			{
				PageTitle = title,
				Description = description,
				PageLayoutName = pageLayout.Name,
				VariationLabel = variationLabel,
				DestPageName = destPageName,
				SourcePageUrl = sourcePageUrl,
				jobType = VariationJobType.CreateTargetPage
			};
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(PropagatePagesPayLoadItem));
			using (StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture))
			{
				xmlSerializer.Serialize(stringWriter, o);
				string strTextPayload = stringWriter.ToString();
				sPSite.AddWorkItem(Guid.Empty, DateTime.UtcNow, PropogateVariationPageJobDefinition.PropogateVariationPageWorkItemGuid, sPWeb.ID, sPWeb.ParentWebId, 1, fSetWebId: false, Guid.Empty, Guid.Empty, sPWeb.CurrentUser.ID, null, strTextPayload, Guid.Empty);
			}
			CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(sPSite);
			using (new ThreadCultureScope(cachedVariationSettings.RootWebLocale, cachedVariationSettings.RootWebUICulture))
			{
				IVariationsLog variationsLog = VariationsLogFactory.CreateLogger(Resources.GetString("VariationsCreatePageBackgroundJobTitle"), LongRunningOperationJob.OperationType.VariationCreatePage, sPWeb);
				variationsLog.AddSuccess(Resources.GetFormattedString("CreateVariationPageJobSubmitted", sourcePageUrl));
				variationsLog.CloseSiteAndWeb();
			}
		});
		string secondPart = string.Format(CultureInfo.InvariantCulture, SubmitVariationsPage.submitVariationsPageUrl, new object[3]
		{
			SPHttpUtility.UrlKeyValueEncode(SourceUrl),
			SPHttpUtility.UrlKeyValueEncode(SubmitVariationsPage.submitVariationTypeCreatePage),
			SPHttpUtility.UrlKeyValueEncode(sourcePageUrl)
		});
		secondPart = CommonUtilities.ConcatUrls(SPUtility.GetWebLayoutsFolder(base.CurrentPublishingWeb.Web), secondPart);
		SPUtility.Redirect(secondPart, SPRedirectFlags.Default, Context);
	}

	private void PopulateLayoutsForBuddyPages(PublishingWeb targetArea)
	{
		if (targetArea == null)
		{
			targetArea = base.CurrentPublishingWeb;
		}
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(PivotPageID);
		PublishingPage publishingPage = new PublishingPage(objectSerializer.ListItem);
		if (publishingPage.Layout != null)
		{
			PageLayout[] availablePageLayouts = targetArea.GetAvailablePageLayouts(publishingPage.Layout.AssociatedContentTypeId);
			if (availablePageLayouts.Length <= 0)
			{
				throw new SPException(Resources.GetString("ErrorMissingLayoutFilesForPageUI"));
			}
			pageTemplatePicker.DataList = DropDownListWithDetails.ItemInfo.PopulateDataList(availablePageLayouts, base.Site);
		}
	}

	private static void HandleUnexpectedException(PublishingPage newPage, Exception exception)
	{
		ULS.SendTraceTag(913273907u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "CreatePage: exception {0} at {1}", exception.Message, exception.StackTrace);
		newPage?.ListItem.Delete();
		throw exception;
	}
}
