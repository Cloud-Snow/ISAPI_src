using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.Packaging;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.Publishing;

internal sealed class SmallBusinessWebsiteFeatureActions
{
	internal sealed class PageLayoutProps
	{
		public string PageLayout { get; set; }

		public string Title { get; set; }

		public string PageContent { get; set; }

		public string PageContent1 { get; set; }
	}

	private const string ResetDefaultPageKey = "ResetDefaultPage";

	private const string DontSaveInTemplateKey = "DontSaveInTemplate";

	private SPFeatureReceiverProperties props;

	private SPSite site;

	private SPWeb web;

	private TaxonomySession taxSession;

	private NavigationTermSet termSet;

	private Dictionary<string, PageLayoutProps> defaultContent;

	internal static bool IsGallatin = SPFarm.Local.Properties["IsCNHosted"] as bool? == true;

	private static readonly string[] WebPartTypeNames = new string[23]
	{
		"Microsoft.Office.InfoPath.Server.Controls.WebUI.BrowserFormWebPart", "Microsoft.Office.Server.Search.WebControls.CatalogItemReuseWebPart", "Microsoft.Office.Server.Search.WebControls.ContentBySearchWebPart", "Microsoft.Office.Server.Search.WebControls.RefinementScriptWebPart", "Microsoft.Office.Server.Search.WebControls.ResultScriptWebPart", "Microsoft.Office.Server.Search.WebControls.SearchBoxScriptWebPart", "Microsoft.Office.Server.Search.WebControls.SearchNavigationWebPart", "Microsoft.Office.Server.Search.WebControls.TaxonomyRefinementScriptWebPart", "Microsoft.Office.Server.WebControls.DocumentSetPropertiesWebPart", "Microsoft.Office.Server.WebControls.DocumentSetContentsWebPart",
		"Microsoft.SharePoint.Publishing.WebControls.ContentByQueryWebPart", "Microsoft.SharePoint.Publishing.WebControls.MediaWebPart", "Microsoft.SharePoint.Publishing.WebControls.SummaryLinkWebPart", "Microsoft.SharePoint.Taxonomy.TermProperty", "Microsoft.SharePoint.WebPartPages.ImageWebPart", "Microsoft.SharePoint.WebPartPages.MembersWebPart", "Microsoft.SharePoint.WebPartPages.PictureLibrarySlideshowWebPart", "Microsoft.SharePoint.WebPartPages.SilverlightWebPart", "Microsoft.SharePoint.WebPartPages.SimpleFormWebPart", "Microsoft.SharePoint.WebPartPages.SPTimelineWebPart",
		"Microsoft.SharePoint.WebPartPages.UserDocsWebPart", "Microsoft.SharePoint.WebPartPages.UserTasksWebPart", "Microsoft.SharePoint.WebPartPages.XmlWebPart"
	};

	private static readonly string CustomSiteActionXml = string.Format(CultureInfo.InvariantCulture, "<?xml version=\"1.0\" encoding=\"utf-8\" ?>\r\n<Console>\r\n    <references>\r\n        <reference\r\n            TagPrefix=\"cms\" \r\n            assembly=\"{0}\"\r\n            namespace=\"Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions\" />\r\n    </references>\r\n", new object[1] { typeof(SmallBusinessWebsiteFeatureHandler).Assembly.FullName }) + "<structure>\r\n        <ConsoleNode ChangedNodeID=\"MenuItem_CreateSite\" ConfigMenu=\"Delete\" />\r\n        <ConsoleNode ChangedNodeID=\"wsaCreateSite\" ConfigMenu=\"Delete\" />\r\n        <ConsoleNode ChangedNodeID=\"wsaManageSiteUIVersion4\" ConfigMenu=\"Delete\" />\r\n        <ConsoleNode ChangedNodeID=\"wsaManageSite\" ConfigMenu=\"Delete\" />\r\n        <ConsoleNode ChangedNodeID=\"wsaCreateRollupHierarchy\" ConfigMenu=\"Delete\" />\r\n        <ConsoleNode ChangedNodeID=\"MenuItem_TakeOffline\" ConfigMenu=\"Delete\" />\r\n        <ConsoleNode ChangedNodeID=\"wsaDesignEditor\" ConfigMenu=\"Delete\" />\r\n        <ConsoleNode ChangedNodeID=\"MenuItem_CreateDocLib\" ConfigMenu=\"Delete\" />\r\n        <ConsoleNode ChangedNodeID=\"MenuItem_SitePermissions\" ConfigMenu=\"Delete\" />\r\n        <ConsoleNode ChangedNodeID=\"MenuItem_ShareThisSite\" ConfigMenu=\"Modify\" Sequence=\"280\" MenuGroupId=\"300\" />\r\n        <ConsoleNode\r\n            ConfigMenu=\"Add\"\r\n            ID=\"wsaGettingStarted\"\r\n            NavigateUrl=\"javascript:(function(){window.open('http://go.microsoft.com/fwlink/?LinkID=325352');}());\"\r\n            DisplayText=\"cms,smallbusinesswebsite_gettingstarted_displaytext\"\r\n            Description=\"cms,smallbusinesswebsite_gettingstarted_description\"\r\n            UseResourceFile=\"true\"\r\n            MenuGroupId=\"400\"\r\n            Sequence=\"100\"\r\n            RequiredRightsMode=\"Any\"\r\n            PermissionContext=\"CurrentSite\" />\r\n        <ConsoleNode\r\n            ConfigMenu=\"Add\"\r\n            ID=\"wsaDesignGallery\"\r\n            NavigateUrl=\"javascript:EnsureScriptFunc('SP.js','SP.Utilities.Utility',function(){location.href=SP.Utilities.Utility.getLayoutsPageUrl('DesignGallery.aspx?Source='+location.pathname)});\"\r\n            DisplayText=\"cms,siteactions_designgallery_displaytext\"\r\n            Description=\"cms,siteactions_designgallery_description\"\r\n            UseResourceFile=\"true\"\r\n            MenuGroupId=\"300\"\r\n            Sequence=\"290\"\r\n            RequiredRightsMode=\"All\"\r\n            PermissionContext=\"CurrentSite\"\r\n            UserRights=\"ViewFormPages|ApplyThemeAndBorder|ApplyStyleSheets|AddAndCustomizePages|Open|ViewPages|OpenItems|ViewListItems\"/>\r\n    </structure>\r\n</Console>";

	private static readonly Guid MasterPageUrlFieldId = new Guid("B65D5645-28C4-44B5-8F87-C49250C5C98C");

	private static readonly Guid ThemeUrlId = new Guid("F0490CD6-93E0-42BD-8DE3-1BE68E3045F1");

	private static readonly Guid NameId = new Guid("bfc6f32c-668c-43c4-a903-847cca2f9b3c");

	private static readonly Guid ImageUrlId = new Guid("833CB87D-835F-4FA7-8927-E781C890F023");

	private static readonly Guid FontSchemeUrlId = new Guid("B5DFC328-900E-4306-93E1-43C74A847320");

	private static readonly Guid ThemeCatalogNameId = new Guid("8553196d-ec8d-4564-9861-3dbe931050c8");

	private static readonly string[] FieldsToRemoveFromPagesView = new string[5] { "PublishingStartDate", "PublishingExpirationDate", "CheckoutUser", "PublishingContact", "PublishingPageLayout" };

	private static readonly string[] ListUrlsToDelete = new string[5] { "PublishingImages", "Reports List", "SiteCollectionDocuments", "SiteCollectionImages", "WorkflowTasks" };

	private static readonly string[] BlogWebPartsToRemove = new string[3] { "BlogAdmin.dwp", "BlogArchives.dwp", "BlogYearArchive.dwp" };

	private Dictionary<string, PageLayoutProps> DefaultContent => defaultContent;

	internal bool CanActivate => PublishingWeb.IsPublishingWeb(web);

	internal void ExecuteActions(SPFeatureReceiverProperties properties, bool enableTaxonomyActions, Action action)
	{
		CommonUtilities.ConfirmNotNull(props = properties, "properties");
		CommonUtilities.ConfirmNotNull(props.Feature, "properties.Feature");
		SPSite sPSite = props.Feature.Parent as SPSite;
		CommonUtilities.ConfirmNotNull(sPSite, "properties.Feature.Parent");
		using (site = new SPSite(sPSite.ID))
		{
			web = site.RootWeb;
			CmsSecurityUtilities.RunWithWebCulture(web, delegate
			{
				ULS.SendTraceTag(4244387u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "SmallBusinessWebsiteFeatureHandler: Using UI culture {0}", CultureInfo.CurrentUICulture.ToString());
				if (enableTaxonomyActions)
				{
					InitTaxonomySessionAndTermset();
				}
				InitDefaultContent();
				action();
				if (enableTaxonomyActions)
				{
					CommitTermStoreChanges();
				}
			});
		}
		web = null;
		site = null;
	}

	internal void InitDefaultContent()
	{
		defaultContent = new Dictionary<string, PageLayoutProps>(4)
		{
			{
				"default.aspx",
				new PageLayoutProps
				{
					PageLayout = "SBFullPageLayout.aspx",
					Title = Resources.GetString("SmallBusinessWebsiteHomePageTitle"),
					PageContent = GetHomePageContent()
				}
			},
			{
				Resources.GetString("SmallBusinessWebsiteAboutUsPageTitle").Replace(" ", "-") + ".aspx",
				new PageLayoutProps
				{
					PageLayout = "SBFullPageLayout.aspx",
					Title = Resources.GetString("SmallBusinessWebsiteAboutUsPageTitle"),
					PageContent = GetAboutUsPageContent()
				}
			},
			{
				Resources.GetString("SmallBusinessWebsiteContactUsPageTitle").Replace(" ", "-") + ".aspx",
				new PageLayoutProps
				{
					PageLayout = "SBTwoColumnLeftLayout.aspx",
					Title = Resources.GetString("SmallBusinessWebsiteContactUsPageTitle"),
					PageContent = GetContactUsLeftPageContent(),
					PageContent1 = GetContactUsRightPageContent()
				}
			},
			{
				Resources.GetString("SmallBusinessWebsiteDirectionsPageTitle").Replace(" ", "-") + ".aspx",
				new PageLayoutProps
				{
					PageLayout = "SBTwoColumnLeftLayout.aspx",
					Title = Resources.GetString("SmallBusinessWebsiteDirectionsPageTitle"),
					PageContent = GetDirectionsLeftPageContent(),
					PageContent1 = GetDirectionsRightPageContent()
				}
			}
		};
	}

	internal void DeactivateFeatures()
	{
		ULS.SendTraceTag(4244416u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Deactivating N/A features.");
		SPFeatureCollection features = web.Features;
		if (features[WssFeatureIds.SimpleSolution] != null)
		{
			features.Remove(WssFeatureIds.SimpleSolution);
		}
		if (features[FeatureIds.MetadataNavigationAndFiltering] != null)
		{
			features.Remove(FeatureIds.MetadataNavigationAndFiltering);
		}
		SPFeatureCollection features2 = site.Features;
		if (features2[FeatureIds.SearchDrivenContent] != null)
		{
			features2.Remove(FeatureIds.SearchDrivenContent);
		}
		if (features2[DlcFeatureIds.Reporting] != null)
		{
			features2.Remove(DlcFeatureIds.Reporting);
		}
		if (features2[FeatureIds.CrossSitePublishing] != null)
		{
			features2.Remove(FeatureIds.CrossSitePublishing);
		}
	}

	internal void DeleteWebParts()
	{
		ULS.SendTraceTag(4244417u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Delete {0} web parts.", WebPartTypeNames.Length);
		SPList catalog = web.GetCatalog(SPListTemplateType.WebPartCatalog);
		if (catalog == null)
		{
			ULS.SendTraceTag(4244418u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "SmallBusinessWebsiteFeatureHandler: Web Part Gallery list not found.");
			return;
		}
		checked
		{
			StringBuilder stringBuilder = new StringBuilder("<Where><In><FieldRef Name='WebPartTypeName'/><Values>", WebPartTypeNames.Length * 160);
			string[] webPartTypeNames = WebPartTypeNames;
			foreach (string arg in webPartTypeNames)
			{
				stringBuilder.AppendFormat("<Value Type='Text'>{0}</Value>", arg);
			}
			SPListItemCollection items = catalog.GetItems(new SPQuery
			{
				Query = stringBuilder.Append("</Values></In></Where>").ToString(),
				RowLimit = (uint)catalog.ItemCount,
				ViewFields = string.Empty,
				ViewFieldsOnly = true
			});
			IEnumerable<int> enumerable = from SPListItem item in items
				select item.ID;
			foreach (int item in enumerable)
			{
				catalog.GetItemById(item)?.Delete();
			}
		}
	}

	internal void ActivateFeatures()
	{
		ULS.SendTraceTag(4244419u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Activating dependency features.");
		SPFeatureCollection features = site.Features;
		SPFeatureCollection features2 = web.Features;
		if (features[FeatureIds.XmlSitemap] == null)
		{
			features.Add(FeatureIds.XmlSitemap);
		}
		if (features2[WssFeatureIds.ContactsList] == null)
		{
			features2.Add(WssFeatureIds.ContactsList);
		}
	}

	internal void ReplaceCustomSiteActionFile()
	{
		ULS.SendTraceTag(4244420u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Replacing CustomSiteAction.xml.");
		SPList catalog = web.GetCatalog(SPListTemplateType.MasterPageCatalog);
		SPFolder subFolder = SPFolderHierarchy.GetSubFolder(catalog.RootFolder, "Editing Menu", fEnsure: true);
		ProvisioningHelper.AddOrReplaceFileInFolder(subFolder, "CustomSiteAction.xml", CustomSiteActionXml, allowReplace: true);
	}

	internal static bool HasView(SPList list, string viewName)
	{
		foreach (SPView view in list.Views)
		{
			if (view.Title.Equals(viewName, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	internal void CreateMasterPagePreviewsView()
	{
		ULS.SendTraceTag(4244421u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Creating Master Page Previews view.");
		string text = Resources.GetString("MasterPagePreviewsViewTitle");
		SPList catalog = web.GetCatalog(SPListTemplateType.MasterPageCatalog);
		if (HasView(catalog, text))
		{
			ULS.SendTraceTag(4244422u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Master Page Previews view already exist; returning.");
			return;
		}
		SPField sPField = catalog.Fields[SPBuiltInFieldId.LinkFilename];
		StringCollection stringCollection = new StringCollection();
		stringCollection.Add(catalog.Fields[SPBuiltInFieldId.DocIcon].InternalName);
		stringCollection.Add(sPField.InternalName);
		StringCollection strCollViewFields = stringCollection;
		string strQuery = "<OrderBy><FieldRef Name=\"" + sPField.InternalName + "\" /></OrderBy>" + "<Where>\r\n\t<Eq>\r\n\t\t<FieldRef Name=\"ContentType\" />\r\n\t\t<Value Type=\"Text\">Master Page Preview</Value>\r\n\t</Eq>\r\n</Where>";
		SPView sPView = catalog.Views.Add("MasterPagePreviewsViewName", strCollViewFields, strQuery, 15u, bPaged: true, bMakeViewDefault: false);
		sPView.Title = text;
		sPView.Update();
		ULS.SendTraceTag(4244423u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Master Page Previews view has been created.");
	}

	internal void HideToggleShowHideButton()
	{
		ULS.SendTraceTag(4244424u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Hide Show/Hide Ribbon button.");
		CommonUtilities.SetBooleanProperty(web.AllProperties, "__DisplayShowHideRibbonActionId", newValue: false);
		ULS.SendTraceTag(4244425u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Show/Hide Ribbon button is now hidden.");
	}

	internal void ChangeWelcomeUrl(bool useTempLocation)
	{
		ULS.SendTraceTag(4244426u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Change the Welcome URL.");
		if (useTempLocation)
		{
			SetWelcomeUrl("Error.aspx");
		}
		else
		{
			SetWelcomeUrl("default.aspx");
		}
		ULS.SendTraceTag(4244427u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Welcome URL has been changed!");
	}

	internal void SetWelcomeUrl(string page)
	{
		ULS.SendTraceTag(4244428u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: SetWelcomeUrl to " + page);
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		string url = publishingWeb.PagesList.RootFolder.Url;
		string defaultPageUrl = CommonUtilities.ConcatUrls(url, page);
		publishingWeb.DefaultPageUrl = defaultPageUrl;
		publishingWeb.Update();
		ULS.SendTraceTag(4244429u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Welcome URL has been changed to " + page);
	}

	internal void DeleteMasterPreviewFiles()
	{
		ULS.SendTraceTag(4244430u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Removing seattle.preview from the master page gallery.");
		SPDocumentLibrary sPDocumentLibrary = (SPDocumentLibrary)site.GetCatalog(SPListTemplateType.MasterPageCatalog);
		if (sPDocumentLibrary == null)
		{
			return;
		}
		List<SPListItem> list = new List<SPListItem>();
		foreach (SPListItem item in sPDocumentLibrary.Items)
		{
			string name = item.Name;
			if (name.EndsWith("SEATTLE.PREVIEW", StringComparison.OrdinalIgnoreCase))
			{
				list.Add(item);
			}
		}
		foreach (SPListItem item2 in list)
		{
			item2.Delete();
		}
	}

	internal void DeleteColorThemes()
	{
		ULS.SendTraceTag(4244431u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Delete SP OOB color themes.");
		SPList catalog = web.GetCatalog(SPListTemplateType.ThemeCatalog);
		if (catalog == null)
		{
			return;
		}
		List<SPListItem> list = catalog.Items.Cast<SPListItem>().ToList();
		foreach (SPListItem item in list)
		{
			string text = item[ThemeCatalogNameId].ToString().ToUpperInvariant();
			if (!text.Contains("FONTSCHEME") && !text.Contains("PALETTE_PUB") && !text.Contains("SHAREPOINT"))
			{
				item.Delete();
			}
		}
	}

	internal void UpdateComposedLooksEntries()
	{
		ULS.SendTraceTag(4244432u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Delete default SP OOB composed looks and add SBW specific ones.");
		List<Tuple<string, string, string, string, string>> list = CreateComposedLooksList();
		SPList catalog = web.GetCatalog(SPListTemplateType.DesignCatalog);
		checked
		{
			if (catalog != null)
			{
				List<SPListItem> list2 = catalog.Items.Cast<SPListItem>().ToList();
				int num = 0;
				foreach (SPListItem item in list2)
				{
					num++;
					if (num == 1)
					{
						item[MasterPageUrlFieldId] = ReplaceSiteAndSiteCollectionToken(list[10].Item2);
						item[ThemeUrlId] = ReplaceSiteAndSiteCollectionToken(list[10].Item3);
						item[ImageUrlId] = ReplaceSiteAndSiteCollectionToken(list[10].Item4);
						item[FontSchemeUrlId] = ReplaceSiteAndSiteCollectionToken(list[10].Item5);
						item[FieldId.SBWIncludeInPackage] = false;
						item.Update();
					}
					else
					{
						item.Delete();
					}
				}
				int num2 = 1;
				foreach (Tuple<string, string, string, string, string> item2 in list)
				{
					SPListItem sPListItem = catalog.Items.Add();
					sPListItem[FieldId.DesignGalleryDisplayOrder] = num2;
					sPListItem[FieldId.Title] = item2.Item1;
					sPListItem[NameId] = item2.Item1;
					sPListItem[MasterPageUrlFieldId] = ReplaceSiteAndSiteCollectionToken(item2.Item2);
					sPListItem[ThemeUrlId] = ReplaceSiteAndSiteCollectionToken(item2.Item3);
					sPListItem[ImageUrlId] = ReplaceSiteAndSiteCollectionToken(item2.Item4);
					string value = ReplaceSiteAndSiteCollectionToken(item2.Item5);
					if (!string.IsNullOrEmpty(value))
					{
						sPListItem[FontSchemeUrlId] = value;
					}
					sPListItem[FieldId.SBWIncludeInPackage] = false;
					sPListItem.Update();
					num2++;
				}
			}
			SPTheme sPTheme = CreateThemeAndApplyToWeb(ReplaceSiteAndSiteCollectionToken(list[10].Item3), ReplaceSiteAndSiteCollectionToken(list[10].Item4), ReplaceSiteAndSiteCollectionToken(list[10].Item5));
			sPTheme.ApplyTo(web, shareGenerated: true);
		}
	}

	internal static List<Tuple<string, string, string, string, string>> CreateComposedLooksList()
	{
		List<Tuple<string, string, string, string, string>> list = new List<Tuple<string, string, string, string, string>>();
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeArt", "oslo.master", "palette_pub001.spcolor", "image_bg101.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeBakery", "oslo.master", "palette_pub002.spcolor", "image_bg102.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeBeach", "berlin.master", "palette_pub003.spcolor", "image_bg103.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeCalm", "oslo.master", "palette_pub021.spcolor", "image_bg121.jpg", "fontscheme001.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeCanvas", "oslo.master", "palette_pub022.spcolor", "image_bg122.jpg", "fontscheme001.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeCelebration", "berlin.master", "palette_pub004.spcolor", "image_bg104.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeCloudy", "oslo.master", "palette_pub022.spcolor", "image_bg123.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeCafe", "oslo.master", "palette_pub005.spcolor", "image_bg105.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeConstruction", "berlin.master", "palette_pub006.spcolor", "image_bg106.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeCorporate", "oslo.master", "palette_pub007.spcolor", "image_bg107.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeDefault", "oslo.master", "palette_pub008.spcolor", "image_bg108.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeDemin", "oslo.master", "palette_pub023.spcolor", "image_bg124.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeDots", "lyon.master", "palette_pub024.spcolor", "image_bg126.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeEstate", "oslo.master", "palette_pub027.spcolor", "image_bg131.jpg", "fontscheme001.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeFashion", "berlin.master", "palette_pub009.spcolor", "image_bg109.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeGolf", "lyon.master", "palette_pub020.spcolor", "image_bg127.jpg", "fontscheme001.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeGreen", "lyon.master", "palette_pub025.spcolor", "image_bg128.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeGuitar", "oslo.master", "palette_pub028.spcolor", "image_bg132.jpg", "fontscheme001.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeHotel", "oslo.master", "palette_pub010.spcolor", "image_bg110.jpg", "fontscheme001.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeIndustrial", "berlin.master", "palette_pub011.spcolor", "image_bg111.jpg", "fontscheme001.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeInk", "tokyo.master", "palette_pub014.spcolor", "image_bg136.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeKids", "tokyo.master", "palette_pub018.spcolor", "image_bg137.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeLandscaping", "berlin.master", "palette_pub012.spcolor", "image_bg112.jpg", "fontscheme003.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeLodge", "berlin.master", "palette_pub013.spcolor", "image_bg113.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeMaritime", "oslo.master", "palette_pub007.spcolor", "image_bg133.jpg", "fontscheme001.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeOrange", "lyon.master", "palette_pub026.spcolor", "image_bg129.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeOrnament", "tokyo.master", "palette_pub019.spcolor", "image_bg138.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemePaper", "oslo.master", "palette_pub022.spcolor", "image_bg125.jpg", "fontscheme003.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemePolkadot", "lyon.master", "palette_pub016.spcolor", "image_bg130.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemePortfolio", "oslo.master", "palette_pub014.spcolor", "image_bg114.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeRestaurant", "berlin.master", "palette_pub015.spcolor", "image_bg115.jpg", "fontscheme001.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeRosebud", "oslo.master", "palette_pub029.spcolor", "image_bg134.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeSoup", "berlin.master", "palette_pub016.spcolor", "image_bg116.jpg", "fontscheme003.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeSpa", "oslo.master", "palette_pub017.spcolor", "image_bg117.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeStripes", "oslo.master", "palette_pub027.spcolor", "image_bg135.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeSummer", "tokyo.master", "palette_pub018.spcolor", "image_bg139.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeSunflower", "berlin.master", "palette_pub018.spcolor", "image_bg118.jpg", "fontscheme002.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteSushi", "oslo.master", "palette_pub019.spcolor", "image_bg119.jpg", ""));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeTennis", "oslo.master", "palette_pub020.spcolor", "image_bg120.jpg", "fontscheme003.spfont"));
		list.Add(CreateComposedLooksEntry("SmallBusinessWebsiteThemeVegetarian", "tokyo.master", "palette_pub030.spcolor", "image_bg140.jpg", ""));
		return list;
	}

	internal static Tuple<string, string, string, string, string> CreateComposedLooksEntry(string name, string masterpage, string colortheme, string imageName, string fontscheme)
	{
		imageName = (string.IsNullOrEmpty(imageName) ? "" : CommonUtilities.ConcatUrls("/", SPUtility.ContextLayoutsFolder, "/images/", imageName));
		if (!string.IsNullOrEmpty(fontscheme))
		{
			fontscheme = CommonUtilities.ConcatUrls("~sitecollection/_catalogs/theme/15/", fontscheme);
		}
		return new Tuple<string, string, string, string, string>(Resources.GetString(name), CommonUtilities.ConcatUrls("~site/_catalogs/masterpage/", masterpage), CommonUtilities.ConcatUrls("~sitecollection/_catalogs/theme/15/", colortheme), imageName, fontscheme);
	}

	internal SPTheme CreateThemeAndApplyToWeb(string paletteUrl, string imageUrl, string fontSchemeUrl)
	{
		SPTheme sPTheme = null;
		SPFile spFile = GetSpFile(paletteUrl, "color palette");
		Uri result = null;
		if (!string.IsNullOrEmpty(imageUrl) && !Uri.TryCreate(imageUrl, UriKind.RelativeOrAbsolute, out result))
		{
			string text = Resources.GetString("SmallBusinessWebsiteFeatureCannotBeActivated");
			ULS.SendTraceTag(4244433u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, text + " - The image URL is invalid.");
			throw new SPException(text);
		}
		SPFile fontSchemeFile = null;
		if (!string.IsNullOrEmpty(fontSchemeUrl))
		{
			fontSchemeFile = GetSpFile(fontSchemeUrl, "font scheme");
		}
		return SPTheme.Open(SPResource.GetString(CultureInfo.CurrentUICulture, "DesignGalleryCurrentItemName"), spFile, fontSchemeFile, result);
	}

	internal SPFile GetSpFile(string fileUrl, string fileTypeForMessage)
	{
		SPFile sPFile = null;
		try
		{
			if (!string.IsNullOrEmpty(fileUrl))
			{
				SPWeb rootWeb;
				if (fileUrl.StartsWith(web.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase))
				{
					rootWeb = web;
				}
				else
				{
					if (!fileUrl.StartsWith(site.RootWeb.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase))
					{
						string text = Resources.GetString("SmallBusinessWebsiteFeatureCannotBeActivated");
						ULS.SendTraceTag(4244434u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, text + " - The " + fileTypeForMessage + " URL must be in either the current web or in the site collection root web.");
						throw new SPException(text);
					}
					rootWeb = site.RootWeb;
				}
				sPFile = rootWeb.GetFile(fileUrl);
				if (sPFile == null || !sPFile.Exists)
				{
					string text2 = Resources.GetString("SmallBusinessWebsiteFeatureCannotBeActivated");
					ULS.SendTraceTag(4244435u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, text2 + " - The " + fileTypeForMessage + " URL refers to a file that cannot be found.");
					throw new SPException(text2);
				}
			}
		}
		catch (ArgumentException ex)
		{
			string text3 = Resources.GetString("SmallBusinessWebsiteFeatureCannotBeActivated");
			ULS.SendExceptionTag(4244436u, ULSCat.msoulscat_CMS_Provisioning, ex, text3 + " - The " + fileTypeForMessage + " URL is invalid.");
			throw new SPException(text3);
		}
		catch (FileNotFoundException ex2)
		{
			string text4 = Resources.GetString("SmallBusinessWebsiteFeatureCannotBeActivated");
			ULS.SendExceptionTag(4244437u, ULSCat.msoulscat_CMS_Provisioning, ex2, text4 + " - The " + fileTypeForMessage + " URL refers to a file that cannot be found.");
			throw new SPException(text4);
		}
		return sPFile;
	}

	internal string ReplaceSiteAndSiteCollectionToken(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return value;
		}
		string text = site.ServerRelativeUrl;
		if (text != null && !text.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text += "/";
		}
		string text2 = web.ServerRelativeUrl;
		if (text2 != null && !text2.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text2 += "/";
		}
		return value.Replace("~sitecollection/", text).Replace("~site/", text2);
	}

	internal void ModifyComposedLooksList()
	{
		ULS.SendTraceTag(4244438u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Modify the Composed Looks list.");
		SPList catalog = web.GetCatalog(SPListTemplateType.DesignCatalog);
		if (catalog == null)
		{
			ULS.SendTraceTag(4244439u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Could not find Composed Looks list (_catalogs/design)");
			throw new SPException(Resources.GetString("CouldNotFindComposedLooksList"));
		}
		if (catalog.Fields.Contains(FieldId.DesignGalleryDisplayOrder))
		{
			SPField sPField = catalog.Fields[FieldId.DesignGalleryDisplayOrder];
			ULS.SendTraceTag(4244440u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Hidding DisplayOrder field in Composed Looks");
			SPView defaultView = catalog.DefaultView;
			if (defaultView.ViewFields.Exists("DisplayOrder"))
			{
				defaultView.ViewFields.Delete(sPField);
				defaultView.Update();
			}
			sPField.DefaultValue = "10000";
			sPField.Update();
		}
		SPView viewByBaseViewId = catalog.Views.GetViewByBaseViewId("2");
		ULS.SendTraceTag(4244441u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Adding PackageGuid, PackageVersion, PackageName fields to Composed Looks list");
		if (!catalog.Fields.Contains(FieldId.SBWPackageGuid))
		{
			SPField field = web.Fields[FieldId.SBWPackageGuid];
			catalog.Fields.Add(field);
			viewByBaseViewId?.ViewFields.Add(field);
		}
		if (!catalog.Fields.Contains(FieldId.SBWPackageName))
		{
			SPField field2 = web.Fields[FieldId.SBWPackageName];
			catalog.Fields.Add(field2);
			viewByBaseViewId?.ViewFields.Add(field2);
		}
		if (!catalog.Fields.Contains(FieldId.SBWPackageVersion))
		{
			SPField field3 = web.Fields[FieldId.SBWPackageVersion];
			catalog.Fields.Add(field3);
			viewByBaseViewId?.ViewFields.Add(field3);
		}
		ULS.SendTraceTag(4244442u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Adding IncludeInPackage field to Composed Looks list");
		if (!catalog.Fields.Contains(FieldId.SBWIncludeInPackage))
		{
			catalog.Fields.Add(web.Fields[FieldId.SBWIncludeInPackage]);
		}
		viewByBaseViewId.Update();
		catalog.Update();
	}

	internal void ModifyPagesGalleryView()
	{
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		SPList pagesList = publishingWeb.PagesList;
		SPView defaultView = pagesList.DefaultView;
		ULS.SendTraceTag(4244443u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Removing following fields from Pages library default view: 'PublishingStartDate', 'PublishingExpirationDate', 'CheckoutUser', 'PublishingContact' and 'PublishingPageLayout'.");
		string[] fieldsToRemoveFromPagesView = FieldsToRemoveFromPagesView;
		foreach (string text in fieldsToRemoveFromPagesView)
		{
			if (defaultView.ViewFields.Exists(text))
			{
				defaultView.ViewFields.Delete(text);
			}
		}
		SPField sPField = pagesList.Fields[SPBuiltInFieldId._ModerationStatus];
		string internalName = sPField.InternalName;
		if (!defaultView.ViewFields.Exists(internalName))
		{
			defaultView.ViewFields.Add(internalName);
		}
		defaultView.Update();
	}

	internal void CreateSiteElementsList()
	{
		string urlName = "Site Elements";
		string text = Resources.GetString(ResourceFileType.Templates, "list_siteelements_name");
		string description = Resources.GetString(ResourceFileType.Templates, "list_siteelements_description");
		try
		{
			SPWeb sPWeb = web;
			SPListCollection lists = sPWeb.Lists;
			bool newListCreated = false;
			SPList sPList = ProvisioningHelper.AddList(lists, urlName, text, description, WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				sPList.Update();
			}
			ProvisioningHelper.DisableCrawlOnList(sPList);
			if (!sPList.Fields.Contains(FieldId.SBWSiteElementDisplayName) && !sPList.Fields.Contains(FieldId.SBWSiteElementContents))
			{
				sPList.Fields.Add(web.Fields[FieldId.SBWSiteElementDisplayName]);
				sPList.Fields.Add(web.Fields[FieldId.SBWSiteElementContents]);
			}
			SPField sPField = sPList.Fields[SPBuiltInFieldId.Title];
			sPField.Title = Resources.GetString(ResourceFileType.Templates, "column_siteelementtitle_displayname");
			sPField.Indexed = true;
			sPField.EnforceUniqueValues = true;
			sPField.Update();
			SPView defaultView = sPList.DefaultView;
			if (!defaultView.ViewFields.Exists("DisplayName"))
			{
				defaultView.ViewFields.Add(sPList.Fields[FieldId.SBWSiteElementDisplayName]);
				defaultView.Update();
			}
			AddDefaultSiteElements(sPList, web);
			ULS.SendTraceTag(4244445u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", text);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(4244446u, ULSCat.msoulscat_CMS_Provisioning, ex, "Create SiteElements list failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", text), ex);
		}
	}

	internal void UpgradeDefaultSiteElements()
	{
		try
		{
			SPList list = web.GetList(CommonUtilities.ConcatUrls(web.ServerRelativeUrl, "Site Elements"));
			AddDefaultSiteElements(list, web);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(4244447u, ULSCat.msoulscat_CMS_Provisioning, ex, "Upgrade SiteElements Exception while getting list: {0}.", "Site Elements");
		}
	}

	internal static void AddDefaultSiteElements(SPList siteElementsList, SPWeb web)
	{
		AddSiteElementItemToListIfNotExisting(siteElementsList, "PageFooter", Resources.GetString(ResourceFileType.Templates, "defaultlistcontent_siteelementslist_footerdisplayname"), "<p style=\"text-align: center;\">" + Resources.GetString(ResourceFileType.Templates, "defaultlistcontent_siteelementslist_footercontents") + "</p>");
		string text = Resources.GetString(ResourceFileType.Templates, "defaultlistcontent_siteelementslist_headercontents");
		text = "<span class=\"ms-verticalAlignMiddle\">" + text + "</span>";
		StringBuilder stringBuilder = new StringBuilder();
		if (!IsGallatin)
		{
			stringBuilder.AppendFormat(CultureInfo.CurrentCulture, text, "", "http://www.twitter.com/", "/" + SPUtility.ContextLayoutsFolder + "/images/twitter-icon.png", "class=\"ms-verticalAlignMiddle\" style=\"padding-bottom: 4px;\"");
			stringBuilder.AppendFormat(CultureInfo.CurrentCulture, text, "style=\"margin-left:7px;\"", "http://www.facebook.com/", "/" + SPUtility.ContextLayoutsFolder + "/images/facebook-icon.png", "class=\"ms-verticalAlignMiddle\" style=\"padding-bottom: 4px;\"");
		}
		else
		{
			ULS.SendTraceTag(4794380u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureActions.SocialIcons: Facebook and Twitter icons were disabled due to restrictions for Gallatin.");
		}
		string urlToEncode = CommonUtilities.ConcatUrls(web.ServerRelativeUrl, SPUtility.ContextLayoutsFolder, "authenticate.aspx?Source=") + web.ServerRelativeUrl;
		urlToEncode = SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: false, encodeUnicodeCharacters: false);
		string value = "<a href='" + urlToEncode + "' class='ms-metadata ms-verticalAlignMiddle' style='margin-left: 7px; white-space: nowrap;'>" + SPHttpUtility.HtmlEncode(Resources.GetString("HtmlDesignSignInName")) + "</a>";
		stringBuilder.Append(value);
		AddSiteElementItemToListIfNotExisting(siteElementsList, "PageHeader", Resources.GetString(ResourceFileType.Templates, "defaultlistcontent_siteelementslist_headerdisplayname"), stringBuilder.ToString());
	}

	internal static void AddSiteElementItemToListIfNotExisting(SPList siteElementsList, string title, string displayName, string contents)
	{
		if (siteElementsList != null)
		{
			StringBuilder stringBuilder = new StringBuilder("<Where><Eq><FieldRef Name='Title'/>");
			stringBuilder = stringBuilder.AppendFormat(CultureInfo.CurrentCulture, "<Value Type='Text'>{0}</Value>", new object[1] { title });
			stringBuilder = stringBuilder.Append("</Eq></Where>");
			SPListItemCollection items = siteElementsList.GetItems(new SPQuery
			{
				Query = stringBuilder.ToString(),
				RowLimit = 1u,
				ViewFields = string.Empty,
				ViewFieldsOnly = true
			});
			if (items.Count == 0)
			{
				SPListItem sPListItem = siteElementsList.Items.Add();
				CommonUtilities.SetTextFieldValue(sPListItem, SPBuiltInFieldId.Title, title);
				CommonUtilities.SetTextFieldValue(sPListItem, FieldId.SBWSiteElementDisplayName, displayName);
				CommonUtilities.SetTextFieldValue(sPListItem, FieldId.SBWSiteElementContents, contents);
				sPListItem.Update();
			}
		}
	}

	internal void ConfigureHtmlFieldSecurity()
	{
		ULS.SendTraceTag(4244448u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Configuring HTML field security.");
		site.AllowExternalEmbedding = ScriptSafeExternalEmbedding.All;
		ULS.SendTraceTag(4244449u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: HTML field security configured.");
	}

	internal void LockMobileChannels()
	{
		ULS.SendTraceTag(4244450u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Lock the Device Channels list.");
		CommonUtilities.SetBooleanProperty(web.AllProperties, "__LockDeviceChannels", newValue: true);
		ULS.SendTraceTag(4244451u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Device Channels list has been locked.");
	}

	internal void ConfigAnonymousAccess()
	{
		ULS.SendTraceTag(4244480u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Enabling anonymous access.");
		web.AnonymousState = SPWeb.WebAnonymousState.Disabled;
		SPList catalog = web.GetCatalog(SPListTemplateType.MasterPageCatalog);
		if (catalog != null)
		{
			catalog.AnonymousPermMask64 = SPBasePermissions.ViewListItems | SPBasePermissions.ViewVersions | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.UseClientIntegration;
			catalog.Update();
		}
		ULS.SendTraceTag(4244481u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Anonymous access is now enabled.");
	}

	internal void ChangeMasterPage()
	{
		web.CustomMasterUrl = CommonUtilities.ConcatUrls(site.ServerRelativeUrl, "/_catalogs/masterpage/oslo.master");
	}

	internal void SetDefaultPageLayout()
	{
		SPFile file = web.GetFile("_catalogs/masterpage" + "/SBFullPageLayout.aspx");
		if (file != null && file.Exists)
		{
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
			publishingWeb.SetDefaultPageLayout(new PageLayout(file.Item), resetAllSubsitesToInherit: false);
		}
	}

	internal static string GetHomePageContent()
	{
		return Resources.GetString("SmallBusinessWebsiteHomePageContent");
	}

	internal static string GetAboutUsPageContent()
	{
		return Resources.GetFormattedString("SmallBusinessWebsiteAboutUsPageContent", "/" + SPUtility.ContextLayoutsFolder + "/images/sbw_aboutus_default.png");
	}

	internal static string GetDirectionsLeftPageContent()
	{
		return Resources.GetString("SmallBusinessWebsiteDirectionsLeftPageContent");
	}

	internal static string GetDirectionsRightPageContent()
	{
		return Resources.GetFormattedString("SmallBusinessWebsiteDirectionsRightPageContent", "/" + SPUtility.ContextLayoutsFolder + "/images/sbw_directions_default.png");
	}

	internal static string GetContactUsLeftPageContent()
	{
		return Resources.GetString("SmallBusinessWebsiteContactUsLeftPageContent");
	}

	internal static string GetContactUsRightPageContent()
	{
		return Resources.GetString("SmallBusinessWebsiteContactUsRightPageContent");
	}

	internal void InitTaxonomySessionAndTermset()
	{
		ULS.SendTraceTag(4244482u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: InitTaxonomySessionAndTermset");
		taxSession = TaxonomyNavigation.CreateTaxonomySessionForEdit(web);
		this.termSet = TaxonomyNavigation.GetTermSetForWeb(web, "CurrentNavigationTaxonomyProvider", includeInheritedSettings: true);
		if (this.termSet == null)
		{
			if (taxSession.DefaultSiteCollectionTermStore == null)
			{
				SPException ex = new SPException(Resources.GetString("SmallBusinessWebsiteTermStoreUnavailable"));
				ULS.SendExceptionTag(4244483u, ULSCat.msoulscat_CMS_Provisioning, ex, "taxsession.DefaultSiteCollectionTermstore is null. We cannot proceed without a connection to this term store.");
				throw ex;
			}
			TermStore defaultSiteCollectionTermStore = taxSession.DefaultSiteCollectionTermStore;
			Group siteCollectionGroup = defaultSiteCollectionTermStore.GetSiteCollectionGroup(site, createIfMissing: true);
			string name = Resources.GetString("TaxonomyNavigationDefaultTermSetName");
			TermSet termSet = siteCollectionGroup.CreateSiteCollectionTermSet(name);
			WebNavigationSettings webNavigationSettings = new WebNavigationSettings(web);
			webNavigationSettings.GlobalNavigation.Source = StandardNavigationSource.TaxonomyProvider;
			webNavigationSettings.GlobalNavigation.TermStoreId = defaultSiteCollectionTermStore.Id;
			webNavigationSettings.GlobalNavigation.TermSetId = termSet.Id;
			webNavigationSettings.CurrentNavigation.Source = StandardNavigationSource.TaxonomyProvider;
			webNavigationSettings.CurrentNavigation.TermStoreId = defaultSiteCollectionTermStore.Id;
			webNavigationSettings.CurrentNavigation.TermSetId = termSet.Id;
			webNavigationSettings.Update(taxSession);
			this.termSet = NavigationTermSet.GetAsResolvedByWeb(termSet, web, "CurrentNavigationTaxonomyProvider");
		}
		if (this.termSet == null)
		{
			SPException ex2 = new SPException(Resources.GetString("SmallBusinessWebsiteTermsetUnavailable"));
			ULS.SendTraceTag(4244484u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Could not create termset in smallbusinesswebsite feature handler");
			throw ex2;
		}
		this.termSet = this.termSet.GetAsEditable(taxSession);
		ULS.SendTraceTag(4244485u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: InitTaxonomySessionAndTermset ended");
	}

	internal void CommitTermStoreChanges()
	{
		termSet.GetTaxonomyTermStore().CommitAll();
		TaxonomyNavigation.FlushTermSetFromCacheWithoutSecurityCheck(site, termSet.TermStoreId, termSet.Id);
	}

	internal void AddFriendlyUrl(string source, string target)
	{
		string defaultPagesListName = PageUtility.DefaultPagesListName;
		SPFeaturePropertyCollection properties = props.Feature.Properties;
		SPFeatureProperty sPFeatureProperty = properties["PagesListUrl"];
		string text = ((sPFeatureProperty == null) ? defaultPagesListName : sPFeatureProperty.Value);
		string text2 = SPUrlUtility.CombineUrl(site.ServerRelativeUrl, text + "/" + source);
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		PublishingPage publishingPage = publishingWeb.GetPublishingPage(text2);
		if (publishingPage == null)
		{
			ULS.SendTraceTag(4244486u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "SmallBusinessWebsiteFeatureHandler: Adding of friendly URL '{0}' failed. Unable to find '{1}'", target, text2);
			return;
		}
		try
		{
			bool flag = false;
			TermSetItem taxonomyTermSetItem = termSet.GetTaxonomyTermSetItem();
			if (taxonomyTermSetItem == null)
			{
				ULS.SendTraceTag(4244487u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Adding of friendly URL '{0}' failed. Unable to retrieve termSetItem", target);
				return;
			}
			foreach (Term term in taxonomyTermSetItem.Terms)
			{
				if (term.Name == target)
				{
					flag = true;
				}
			}
			if (flag)
			{
				ULS.SendTraceTag(4244488u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Friendly URL '{0}' already exists. Not adding", target);
				return;
			}
			FriendlyUrlUtilities.CreateTermAndFriendlyUrl(target, termSet, publishingPage, doCreateFriendlyUrl: true, doAddToNav: false);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(4244489u, ULSCat.msoulscat_CMS_Provisioning, ex, "SmallBusinessWebsiteFeatureHandler: Adding of friendly URL '{0}' for '{1}' failed: {2}", target, text2, ex.Message);
			return;
		}
		publishingPage.IsFriendlyUrlPage = true;
		publishingPage.Update();
		publishingPage.ListItem.File.Publish(string.Empty);
		ULS.SendTraceTag(4244490u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Added friendly URL '{0}' for '{1}'", target, text2);
	}

	internal void RemoveFriendlyUrl(string source, string termName)
	{
		string defaultPagesListName = PageUtility.DefaultPagesListName;
		SPFeaturePropertyCollection properties = props.Feature.Properties;
		SPFeatureProperty sPFeatureProperty = properties["PagesListUrl"];
		string text = ((sPFeatureProperty == null) ? defaultPagesListName : sPFeatureProperty.Value);
		string text2 = SPUrlUtility.CombineUrl(site.ServerRelativeUrl, text + "/" + source);
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		PublishingPage publishingPage = publishingWeb.GetPublishingPage(text2);
		if (publishingPage != null)
		{
			if (publishingPage.IsFriendlyUrlPage)
			{
				publishingPage.IsFriendlyUrlPage = false;
				publishingPage.Update();
				publishingPage.ListItem.File.Publish(string.Empty);
			}
			ULS.SendTraceTag(4244491u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Removing IsFriendlyUrlPage flag for " + text2);
		}
		else
		{
			ULS.SendTraceTag(4244492u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "SmallBusinessWebsiteFeatureHandler: Removing friendly URL '{0}' failed. Unable to find '{1}'", termName, text2);
		}
		try
		{
			TermSetItem taxonomyTermSetItem = termSet.GetTaxonomyTermSetItem();
			if (taxonomyTermSetItem != null && taxonomyTermSetItem.Terms != null)
			{
				Term term = taxonomyTermSetItem.Terms.FirstOrDefault((Term info) => info.Name == termName);
				if (term != null)
				{
					term.Delete();
					taxonomyTermSetItem.TermStore.CommitAll();
					TaxonomyNavigation.FlushTermSetFromCacheWithoutSecurityCheck(site, termSet.TermStoreId, termSet.Id);
					ULS.SendTraceTag(4244493u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Removing term '{0}' succeeded.", termName);
				}
				else
				{
					ULS.SendTraceTag(4244494u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Unable to find term '{0}', skip.", termName);
				}
			}
			else
			{
				ULS.SendTraceTag(4244495u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Removing term '{0}' Failed. Unable to retrieve termSetItem", termName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(4244496u, ULSCat.msoulscat_CMS_Provisioning, ex, "SmallBusinessWebsiteFeatureHandler: Removing friendly URL '{0}' for '{1}' failed: {2}", termName, text2, ex.Message);
		}
	}

	internal void CreatePages()
	{
		ULS.SendTraceTag(4244497u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Create pages.");
		CommonUtilities.ConfirmNotNull(termSet, "this.termSet");
		CommonUtilities.ConfirmNotNull(taxSession, "this.taxSession");
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		foreach (KeyValuePair<string, PageLayoutProps> item in DefaultContent)
		{
			SPFile file = web.GetFile(SPUrlUtility.CombineUrl("_catalogs/masterpage", item.Value.PageLayout));
			if (file == null || !file.Exists || web.GetFile(SPUrlUtility.CombineUrl(PublishingWeb.GetPagesListName(web), item.Key)).Exists)
			{
				continue;
			}
			ULS.SendTraceTag(4244498u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Adding publishing page {0}", item.Key);
			PublishingPage publishingPage = publishingWeb.AddPublishingPage(item.Key, new PageLayout(file.Item));
			string title = item.Value.Title;
			try
			{
				string text = FriendlyUrlUtilities.CreateTermAndFriendlyUrl(title, termSet, publishingPage);
				ULS.SendTraceTag(4244499u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Created term and friendly url for page {0}", text);
				if (item.Key.Equals("default.aspx", StringComparison.OrdinalIgnoreCase))
				{
					NavigationTerm navigationTerm = termSet.FindTermForUrl(text);
					navigationTerm.LinkType = NavigationLinkType.SimpleLink;
					navigationTerm.SimpleLinkUrl = site.ServerRelativeUrl;
				}
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(4244500u, ULSCat.msoulscat_CMS_Provisioning, ex, "SmallBusinessWebsiteFeatureHandler: page '{0}' not created: {1}", item.Key, ex.Message);
				throw;
			}
			publishingPage.Title = title;
			publishingPage.IsFriendlyUrlPage = true;
			if (!string.IsNullOrEmpty(item.Value.PageContent))
			{
				publishingPage.ListItem[FieldId.PublishingPageContent] = item.Value.PageContent;
			}
			if (!string.IsNullOrEmpty(item.Value.PageContent1))
			{
				publishingPage.ListItem[FieldId.SBWPageContent1] = item.Value.PageContent1;
			}
			publishingPage.Update();
			publishingPage.ListItem.File.Publish(string.Empty);
			ULS.SendTraceTag(4244501u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: page created: {0}", item.Key);
		}
	}

	internal void SetWebsiteTitle()
	{
		ULS.SendTraceTag(4244502u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Set website title.");
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		publishingWeb.Title = Resources.GetString("SmallBusinessWebsiteDefaultSiteTitle");
	}

	internal void SetFriendlyUrlFlagOnPages(SPLog upgradeLog)
	{
		string firstPart = CommonUtilities.ConcatUrls(web.ServerRelativeUrl, PublishingWeb.GetPagesListName(web));
		foreach (KeyValuePair<string, PageLayoutProps> item in DefaultContent)
		{
			SetFriendlyUrlFlagOnPage(CommonUtilities.ConcatUrls(firstPart, item.Key), upgradeLog);
		}
		SetFriendlyUrlFlagOnPage(CommonUtilities.ConcatUrls(firstPart, SmallBusinessWebsiteFeature.SearchResultsPagePhysicalUrl), upgradeLog);
		SetFriendlyUrlFlagOnPage(CommonUtilities.ConcatUrls(firstPart, "Blog.aspx"), upgradeLog);
		SetFriendlyUrlFlagOnPage(CommonUtilities.ConcatUrls(firstPart, "Post.aspx"), upgradeLog);
		SetFriendlyUrlFlagOnPage(CommonUtilities.ConcatUrls(firstPart, "Posts.aspx"), upgradeLog);
		SetFriendlyUrlFlagOnPage(CommonUtilities.ConcatUrls(firstPart, "Archives.aspx"), upgradeLog);
	}

	internal void SetFriendlyUrlFlagOnSearchResultsPage()
	{
		SetFriendlyUrlFlagOnPage(CommonUtilities.ConcatUrls(web.ServerRelativeUrl, PublishingWeb.GetPagesListName(web), SmallBusinessWebsiteFeature.SearchResultsPagePhysicalUrl));
	}

	internal void SetFriendlyUrlFlagOnPage(string fileName, SPLog upgradeLog = null)
	{
		try
		{
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
			PublishingPage publishingPage = publishingWeb.GetPublishingPage(fileName);
			if (publishingPage == null)
			{
				ULS.SendTraceTag(4244503u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "SmallBusinessWebsiteFeatureHandler: Unable to retrieve PublishingPage for page '{0}'. Skipping setting of IsFriendlyUrlPage flag", fileName);
				upgradeLog?.Info("Unable to retrieve PublishingPage for page '{0}'. Skipping setting of IsFriendlyUrlPage flag", fileName);
			}
			else if (publishingPage.IsFriendlyUrlPage)
			{
				upgradeLog?.Info("IsFriendlyUrlPage flag already set for page '{0}', skipping", fileName);
			}
			else if (publishingPage.ListItem.File.Level != SPFileLevel.Published)
			{
				publishingPage.IsFriendlyUrlPage = true;
				publishingPage.Update();
				upgradeLog?.Info("Page '{0}' is in draft or checkout mode. IsFriendlyUrlPage flag set, but page not published", fileName);
			}
			else
			{
				publishingPage.IsFriendlyUrlPage = true;
				publishingPage.Update();
				publishingPage.ListItem.File.Publish(string.Empty);
				upgradeLog?.Info("IsFriendlyUrlPage flag for page '{0}' set, and page published", fileName);
				ULS.SendTraceTag(4244504u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Setting IsFriendlyUrlPage flag for page {0}", fileName);
			}
		}
		catch (Exception ex)
		{
			upgradeLog?.Error("Setting IsFriendlyUrlPage flag for page '{0}' threw an exception: {1}", fileName, ex);
			ULS.SendExceptionTag(4244505u, ULSCat.msoulscat_CMS_Provisioning, ex, "SmallBusinessWebsiteFeatureHandler: Setting IsFriendlyUrlPage flag for page {0} failed", fileName);
		}
	}

	internal void SetAvailableWebTemplates()
	{
		ULS.SendTraceTag(4244506u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Remove web templates.");
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		publishingWeb.SetAvailableCrossLanguageWebTemplates(new Collection<SPWebTemplate>(), resetAllSubsitesToInherit: true);
	}

	internal void RemoveWorkflows()
	{
		ULS.SendTraceTag(4244507u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Remove workflows.");
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		SPList pagesList = publishingWeb.PagesList;
		SPWorkflowAssociationCollection workflowAssociations = pagesList.WorkflowAssociations;
		checked
		{
			for (int num = workflowAssociations.Count - 1; num > -1; num--)
			{
				workflowAssociations.Remove(workflowAssociations[num]);
			}
		}
	}

	internal void RemoveContentTypeBindings()
	{
		ULS.SendTraceTag(4244508u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Remove Welcome and Article Page content type bindings");
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		SPContentType sPContentType = CommonUtilities.FindContentTypeOnList(publishingWeb.PagesList.ContentTypes, ContentTypeId.ArticlePage);
		SPContentType sPContentType2 = CommonUtilities.FindContentTypeOnList(publishingWeb.PagesList.ContentTypes, ContentTypeId.WelcomePage);
		if (sPContentType != null)
		{
			try
			{
				publishingWeb.PagesList.ContentTypes.Delete(sPContentType.Id);
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(4244509u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Remove Article content type bindings failed! Still proceeding! " + ex.Message);
			}
		}
		if (sPContentType2 != null)
		{
			try
			{
				publishingWeb.PagesList.ContentTypes.Delete(sPContentType2.Id);
			}
			catch (SPException ex2)
			{
				ULS.SendTraceTag(4244510u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Remove WelcomePage content type bindings failed! Still proceeding! " + ex2.Message);
			}
		}
		ULS.SendTraceTag(4244511u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Welcome and Article content type bindings removed");
	}

	internal void DeleteExistingPages()
	{
		ULS.SendTraceTag(4244512u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Delete OOB pages default.aspx.");
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		string secondPart = Resources.GetString("DefaultPageLayoutName");
		string secondPart2 = CommonUtilities.ConcatUrls(publishingWeb.PagesList.RootFolder.Url, secondPart);
		string strUrl = CommonUtilities.ConcatUrls(publishingWeb.Url, secondPart2);
		PublishingPage publishingPage = publishingWeb.GetPublishingPage(strUrl);
		if (publishingPage != null && !publishingPage.IsDefaultPage)
		{
			publishingPage.ListItem.Delete();
		}
	}

	internal void DeleteExistingTerms()
	{
		foreach (NavigationTerm term in termSet.Terms)
		{
			ULS.SendTraceTag(4244513u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Deleting old term '{0}'.", term.Title);
			term.Delete();
		}
	}

	internal void DisableModerationAndCheckout()
	{
		foreach (SPList list in web.Lists)
		{
			DisableModerationAndCheckoutOnList(list);
		}
	}

	internal static void DisableModerationAndCheckoutOnList(SPList list)
	{
		if (list != null)
		{
			list.ForceCheckout = false;
			list.EnableModeration = false;
			list.Update();
		}
	}

	internal void DisableCheckout()
	{
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		SPList pagesList = publishingWeb.PagesList;
		pagesList.ForceCheckout = false;
		pagesList.Update();
	}

	internal void DeletePageLayouts()
	{
		PublishingSite publishingSite = new PublishingSite(site);
		PageLayoutCollection pageLayouts = publishingSite.PageLayouts;
		SPList catalog = site.GetCatalog(SPListTemplateType.MasterPageCatalog);
		foreach (PageLayout item in pageLayouts)
		{
			SPContentTypeId id = item.AssociatedContentType.Id;
			if ((id.Equals(ContentTypeId.WelcomePage) || id.Equals(ContentTypeId.ArticlePage) || id.Equals(ContentTypeId.EnterpriseWikiPage) || id.Equals(ContentTypeId.SearchBoundPage) || id.Equals(ContentTypeId.RedirectPage) || id.Equals(ContentTypeId.ProjectPage)) && !HasFileChanged(item.File))
			{
				string pageLayoutName = item.Name.Substring(0, checked(item.Name.Length - 5));
				if (pageLayouts.Contains(pageLayoutName, catalog.RootFolder))
				{
					pageLayouts.Delete(pageLayoutName, catalog.RootFolder);
				}
			}
		}
	}

	internal static bool HasFileChanged(SPFile file)
	{
		if (file == null)
		{
			return false;
		}
		string uIVersionLabel = file.UIVersionLabel;
		if (uIVersionLabel.Equals("1.0", StringComparison.OrdinalIgnoreCase))
		{
			return false;
		}
		return true;
	}

	internal void EnsureSiteAssetsLibrary()
	{
		try
		{
			SPList sPList = web.Lists.EnsureSiteAssetsLibrary();
			bool updateRequired = false;
			ProvisioningHelper.EnableFolderCreationOnList(sPList, ref updateRequired);
			if (sPList.AllowDeletion)
			{
				sPList.AllowDeletion = false;
				updateRequired = true;
			}
			if (updateRequired)
			{
				sPList.Update();
			}
			ProvisioningHelper.AddFolder(sPList.RootFolder, "Installed Designs");
			ULS.SendTraceTag(4244514u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "SmallBusinessWebsiteFeatureHandler: EnsureSiteAssetsLibrary for '{0}' library is complete.", "SiteAssets");
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(4244515u, ULSCat.msoulscat_CMS_Provisioning, ex, "SmallBusinessWebsiteFeatureHandler: EnsureSiteAssetsLibrary failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetFormattedString("ErrorProvisioningLibrary", "SiteAssets"), ex);
		}
	}

	internal void ConfigureInstalledDesignsFolders()
	{
		List<string> librariesToExportList = PackagingContextData.LibrariesToExportList;
		foreach (string item in librariesToExportList)
		{
			string text = CommonUtilities.ConcatUrls(item, "Installed Designs");
			ULS.SendTraceTag(4244544u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "SmallBusinessWebsiteFeatureHandler: Configuring folder '{0}' in web '{1}'.", text, web.ServerRelativeUrl);
			SPFolder folder = web.GetFolder(text);
			if (folder.Exists)
			{
				folder.Properties["DontSaveInTemplate"] = "true";
				folder.Update();
				ULS.SendTraceTag(4244545u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "SmallBusinessWebsiteFeatureHandler: Folder '{0}' in web '{1}' is successfully configured.", text, web.ServerRelativeUrl);
			}
			else
			{
				ULS.SendTraceTag(4244546u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "SmallBusinessWebsiteFeatureHandler: Folder '{0}' not found in web '{1}'. Skipping folder configuration.", text, web.ServerRelativeUrl);
			}
		}
	}

	internal void DeleteLists()
	{
		ULS.SendTraceTag(4244547u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Delete OOB lists.");
		string[] listUrlsToDelete = ListUrlsToDelete;
		foreach (string text in listUrlsToDelete)
		{
			SPList list;
			try
			{
				list = web.GetList(CommonUtilities.ConcatUrls(web.ServerRelativeUrl, text));
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(4244548u, ULSCat.msoulscat_CMS_Provisioning, ex, "Exception while deleting list: {0}.", text);
				continue;
			}
			if (!list.AllowDeletion)
			{
				list.AllowDeletion = true;
				list.Update();
			}
			list.Delete();
		}
	}

	internal void ActivateSiteServicesAddinsFeature()
	{
		ULS.SendTraceTag(4244549u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: activate SiteServicesAddins feature");
		if (site != null && site.WebApplication != null && site.WebApplication.Farm != null && site.WebApplication.Farm.FeatureDefinitions[FeatureIds.SiteServicesAddins] != null)
		{
			try
			{
				CommonUtilities.ActivateFeature(site.Features, FeatureIds.SiteServicesAddins, "cms");
				ULS.SendTraceTag(4244550u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: SiteServicesAddins Feature activated on Site at '{0}'.", site.Url);
				return;
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(4244551u, ULSCat.msoulscat_CMS_Publishing, ex, "SmallBusinessWebsiteFeatureHandler: could not activate SiteServicesAddins feature. Site {0}, Error was {1}.", site.ID, ex.Message);
				throw;
			}
		}
		ULS.SendTraceTag(4244552u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: could not activate SiteServicesAddins feature. FeatureDefinition not on the farm.");
	}

	internal static void SetPermissionFlags(SPList list)
	{
		list.BreakRoleInheritance(copyRoleAssignments: true);
		list.AnonymousPermMask64 = SPBasePermissions.ViewListItems | SPBasePermissions.ViewVersions | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.UseClientIntegration;
		list.Update();
	}

	internal void EnableBlog()
	{
		ULS.SendTraceTag(4244553u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Enabling blog.");
		SPFeatureCollection features = web.Features;
		if (features[WssFeatureIds.Blog] != null)
		{
			return;
		}
		features.Add(WssFeatureIds.Blog);
		try
		{
			string strListName = Resources.GetString(ResourceFileType.STSTemplate, "posts_schema_blg_title");
			SPList sPList = web.Lists[strListName];
			SetPermissionFlags(sPList);
			string[] array = new string[2] { "NumComments", "NumCommentsWithLink" };
			for (int i = 0; i < sPList.Views.Count; i = checked(i + 1))
			{
				SPView sPView = sPList.Views[i];
				SPViewFieldCollection viewFields = sPView.ViewFields;
				string[] array2 = array;
				foreach (string text in array2)
				{
					if (viewFields.Exists(text))
					{
						viewFields.Delete(text);
						sPView.Update();
					}
				}
			}
			string[] array3 = array;
			foreach (string staticName in array3)
			{
				SPField sPField = sPList.Fields.TryGetFieldByStaticName(staticName);
				if (sPField != null)
				{
					sPField.Sealed = false;
					sPField.ReadOnlyField = false;
					sPField.Update();
					sPField.Delete();
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(4244554u, ULSCat.msoulscat_CMS_Provisioning, ex, "Failed to configure the Blog Posts list.");
			throw;
		}
		try
		{
			string strListName2 = Resources.GetString(ResourceFileType.STSTemplate, "categories_schema_blg_title");
			SetPermissionFlags(web.Lists[strListName2]);
		}
		catch (Exception ex2)
		{
			ULS.SendExceptionTag(4244555u, ULSCat.msoulscat_CMS_Provisioning, ex2, "Failed to set anonymous permissions on Blog Categories list.");
			throw;
		}
		try
		{
			string strListName3 = Resources.GetString(ResourceFileType.STSTemplate, "comments_schema_blg_title");
			SPList sPList2 = web.Lists[strListName3];
			sPList2.AllowDeletion = true;
			sPList2.Update();
			sPList2.Delete();
		}
		catch (Exception ex3)
		{
			ULS.SendExceptionTag(4244556u, ULSCat.msoulscat_CMS_Provisioning, ex3, "Failed to delete Blog Comments list.");
			throw;
		}
		if (!site.SyndicationEnabled)
		{
			site.SyndicationEnabled = true;
		}
		if (!web.SyndicationEnabled)
		{
			web.SyndicationEnabled = true;
		}
	}

	internal void UpdateBlogToPublishing()
	{
		string blogTermName = Resources.GetString("PublishingBlogBlogText");
		string postTermName = Resources.GetString("PublishingBlogPostText");
		string archiveTermName = Resources.GetString("PublishingBlogArchivesText");
		NavigationTermSet asEditable = termSet.GetAsEditable(taxSession);
		if (asEditable == null)
		{
			ULS.SendTraceTag(4244557u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Adding of friendly URL '{0}' failed. Unable to retrieve termSetItem", blogTermName);
			return;
		}
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		string url = publishingWeb.PagesList.RootFolder.Url;
		string text = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, SPUrlUtility.CombineUrl(url, "Blog.aspx"));
		string text2 = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, SPUrlUtility.CombineUrl(url, "Post.aspx"));
		string text3 = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, SPUrlUtility.CombineUrl(url, "Posts.aspx"));
		string text4 = SPUrlUtility.CombineUrl(web.ServerRelativeUrl, SPUrlUtility.CombineUrl(url, "Archives.aspx"));
		NavigationTerm navigationTerm = asEditable.Terms.FirstOrDefault((NavigationTerm sibling) => sibling.TaxonomyName == blogTermName);
		NavigationTerm navigationTerm2 = asEditable.Terms.FirstOrDefault((NavigationTerm sibling) => sibling.TaxonomyName == postTermName);
		NavigationTerm navigationTerm3 = asEditable.Terms.FirstOrDefault((NavigationTerm sibling) => sibling.TaxonomyName == archiveTermName);
		if (navigationTerm == null)
		{
			navigationTerm = termSet.CreateTerm(blogTermName, NavigationLinkType.FriendlyUrl);
			ULS.SendTraceTag(4244558u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: blog term '{0}' doesn't exist. Creating one", blogTermName);
		}
		navigationTerm.LinkType = NavigationLinkType.FriendlyUrl;
		navigationTerm.TargetUrl.Value = text;
		navigationTerm.CatalogTargetUrl.Value = text3;
		if (navigationTerm2 == null)
		{
			navigationTerm2 = navigationTerm.CreateTerm(postTermName, NavigationLinkType.FriendlyUrl);
		}
		if (navigationTerm3 == null)
		{
			navigationTerm3 = navigationTerm.CreateTerm(archiveTermName, NavigationLinkType.FriendlyUrl);
		}
		navigationTerm2.LinkType = NavigationLinkType.FriendlyUrl;
		navigationTerm2.TargetUrl.Value = text2;
		navigationTerm2.CatalogTargetUrl.Value = text2;
		navigationTerm2.ExcludeFromCurrentNavigation = true;
		navigationTerm2.ExcludeFromGlobalNavigation = true;
		navigationTerm3.LinkType = NavigationLinkType.FriendlyUrl;
		navigationTerm3.TargetUrl.Value = text4;
		navigationTerm3.ExcludeFromCurrentNavigation = true;
		navigationTerm3.ExcludeFromGlobalNavigation = true;
		ProvisionBlogPages(text);
		ProvisionBlogPages(text2);
		ProvisionBlogPages(text3);
		ProvisionBlogPages(text4);
		DeleteBlogWebParts();
	}

	internal void ProvisionBlogPages(string pageUrl)
	{
		try
		{
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
			PublishingPage publishingPage = publishingWeb.GetPublishingPage(pageUrl);
			publishingPage.IsFriendlyUrlPage = true;
			publishingPage.Update();
			if (pageUrl.ToUpperInvariant().Contains("ARCHIVES.ASPX"))
			{
				publishingPage.ListItem.File.Publish(string.Empty);
				return;
			}
			using SPLimitedWebPartManager sPLimitedWebPartManager = publishingPage.ListItem.Web.GetLimitedWebPartManager(pageUrl, PersonalizationScope.Shared);
			SPFile file = sPLimitedWebPartManager.Web.GetFile(pageUrl);
			file.CheckOut();
			string strListName = Resources.GetString(ResourceFileType.STSTemplate, "categories_schema_blg_title");
			SPList sPList = web.Lists[strListName];
			if (sPList == null)
			{
				return;
			}
			SPView sPView = null;
			foreach (SPView view in sPList.Views)
			{
				if (!string.IsNullOrEmpty(view.Url) && view.Url.Contains("summary.aspx"))
				{
					sPView = view;
					break;
				}
			}
			if (sPView == null)
			{
				sPView = sPList.DefaultView;
			}
			XsltListViewWebPart xsltListViewWebPart = new XsltListViewWebPart();
			xsltListViewWebPart.Title = sPList.Title;
			xsltListViewWebPart.Description = sPList.Description;
			xsltListViewWebPart.ListName = sPList.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture);
			xsltListViewWebPart.ViewGuid = ((sPView == null) ? Guid.Empty.ToString("B").ToUpper(CultureInfo.InvariantCulture) : sPView.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture));
			xsltListViewWebPart.ChromeType = PartChromeType.None;
			using (XsltListViewWebPart webPart = xsltListViewWebPart)
			{
				sPLimitedWebPartManager.AddWebPart(webPart, "Right", 2);
				sPLimitedWebPartManager.SaveChanges(webPart);
			}
			string strListName2 = Resources.GetString(ResourceFileType.STSTemplate, "posts_schema_blg_title");
			SPList sPList2 = web.Lists[strListName2];
			if (sPList2 == null)
			{
				return;
			}
			SPView sPView3 = null;
			foreach (SPView view2 in sPList2.Views)
			{
				if (!string.IsNullOrEmpty(view2.Url) && view2.Url.Contains("summary.aspx"))
				{
					sPView3 = view2;
					break;
				}
			}
			if (sPView3 == null)
			{
				sPView3 = sPList2.DefaultView;
			}
			XsltListViewWebPart xsltListViewWebPart2 = new XsltListViewWebPart();
			xsltListViewWebPart2.Title = sPList2.Title;
			xsltListViewWebPart2.Description = sPList2.Description;
			xsltListViewWebPart2.ListName = sPList2.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture);
			xsltListViewWebPart2.ViewGuid = ((sPView3 == null) ? Guid.Empty.ToString("B").ToUpper(CultureInfo.InvariantCulture) : sPView3.ID.ToString("B").ToUpper(CultureInfo.InvariantCulture));
			xsltListViewWebPart2.ChromeType = PartChromeType.None;
			xsltListViewWebPart2.ID = SmallBusinessWebsiteFeature.BlogPageListViewWebPartId;
			using (XsltListViewWebPart webPart2 = xsltListViewWebPart2)
			{
				sPLimitedWebPartManager.AddWebPart(webPart2, "Left", 1);
				sPLimitedWebPartManager.SaveChanges(webPart2);
			}
			if (sPLimitedWebPartManager.WebParts != null && sPLimitedWebPartManager.WebParts.Count != 0)
			{
				IEnumerable<BlogMonthQuickLaunch> source = sPLimitedWebPartManager.WebParts.OfType<BlogMonthQuickLaunch>();
				if (source.Count() != 0)
				{
					BlogMonthQuickLaunch webPart3 = source.ElementAt(0);
					sPLimitedWebPartManager.OpenWebPart(webPart3);
					sPLimitedWebPartManager.MoveWebPart(webPart3, "Right", 1);
					sPLimitedWebPartManager.SaveChanges(webPart3);
				}
			}
			if (pageUrl.ToUpperInvariant().Contains("POST.ASPX") && !IsGallatin)
			{
				ScriptEditorWebPart scriptEditorWebPart = new ScriptEditorWebPart();
				scriptEditorWebPart.Title = " ";
				scriptEditorWebPart.Content = "<div id=\"fb-root\"></div>\r\n                            <div id=\"fb-comments\" class=\"fb-comments\" data-num-posts=\"2\" data-width=\"500\"></div>\r\n                            <script>(function(d, s, id) {\r\n                            var js, fjs = d.getElementsByTagName(s)[0], comments = d.getElementById(\"fb-comments\");\r\n                            comments.setAttribute(\"data-href\", d.location.href);\r\n                            if (d.getElementById(id)) return;\r\n                            var fbLanguage, spLanguage = _spPageContextInfo.currentCultureName;\r\n                            if (spLanguage == \"ar-SA\") {\r\n                                fbLanguage = \"ar_AR\";\r\n                            } else if (spLanguage == \"kk-KZ\") {\r\n                                fbLanguage = \"en-us\";\r\n                            } else if (spLanguage == \"sr-Latn-CS\") {\r\n                                fbLanguage = \"sr_rs\";\r\n                            } else {\r\n                                fbLanguage = spLanguage.replace(\"-\", \"_\");\r\n                            }\r\n                            js = d.createElement(s); js.id = id;\r\n                            js.src = \"//connect.facebook.net/\"+ fbLanguage + \"/all.js#xfbml=1\";\r\n                            fjs.parentNode.insertBefore(js, fjs);\r\n                            }(document, 'script', 'facebook-jssdk'));</script>";
				using ScriptEditorWebPart webPart4 = scriptEditorWebPart;
				sPLimitedWebPartManager.AddWebPart(webPart4, "Left", 2);
				sPLimitedWebPartManager.SaveChanges(webPart4);
			}
			else if (pageUrl.ToUpperInvariant().Contains("POST.ASPX") && IsGallatin)
			{
				ULS.SendTraceTag(4794381u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureActions.FacebookConnector: Facebook connector disabled due to restrictions for Gallatin.");
			}
			if (pageUrl.ToUpperInvariant().Contains("BLOG.ASPX") && !IsGallatin)
			{
				try
				{
					ScriptEditorWebPart scriptEditorWebPart2 = new ScriptEditorWebPart();
					scriptEditorWebPart2.Title = " ";
					scriptEditorWebPart2.Content = "<script>\r\n                                    _spBodyOnLoadFunctions.push(function() {\r\n                                    var list = document.querySelectorAll('ul.ms-blog-postList > li');\r\n                                    for(var i = 0; i < list.length; i++){\r\n                                    blogLink = list[i].querySelector('div > h1 > a').href;\r\n                                    var cNumElement = document.createElement('span');\r\n                                    var link = 'https://www.facebook.com/plugins/comments.php?href=' + encodeURIComponent(blogLink) + '&permalink=1';\r\n                                    cNumElement.innerHTML = '<iframe src=\"' + link + '\" scrolling=\"no\" frameborder=\"0\" style=\"border:none; overflow:hidden; width:130px; height:12px;\" allowTransparency=\"true\"></iframe>';\t\t\t\t\t\t\t\r\n                                    list[i].querySelector('div > div.ms-blog-commandSpace > span').appendChild(cNumElement);\r\n                                    }\r\n                                    });\r\n                                    </script>";
					using ScriptEditorWebPart webPart5 = scriptEditorWebPart2;
					sPLimitedWebPartManager.AddWebPart(webPart5, "Left", 2);
					sPLimitedWebPartManager.SaveChanges(webPart5);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(4261911u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "FacebookCommentCount: FacebookCommentScriptWebpart encountered exception {0}", ex);
					throw;
				}
			}
			else if (pageUrl.ToUpperInvariant().Contains("BLOG.ASPX") && IsGallatin)
			{
				ULS.SendTraceTag(4794382u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureActions.FacebookComments: Facebook comments disabled due to due to restrictions for Gallatin.");
			}
			file.CheckIn(string.Empty);
			file.Update();
			file.Publish(string.Empty);
		}
		catch (Exception ex2)
		{
			ULS.SendExceptionTag(4244559u, ULSCat.msoulscat_CMS_Provisioning, ex2, "SmallBusinessWebsiteFeatureHandler: ProvisionBlogPages failed.");
			throw;
		}
	}

	internal void DeleteBlogWebParts()
	{
		string[] blogWebPartsToRemove = BlogWebPartsToRemove;
		foreach (string text in blogWebPartsToRemove)
		{
			if (web.TryGetFile("_catalogs/wp/" + text, out var file))
			{
				file.Delete();
			}
		}
	}

	internal void UseRemoteAPIsPermissionSetting()
	{
		site.UpdateClientObjectModelUseRemoteAPIsPermissionSetting(requireUseRemoteAPIs: true);
	}

	internal void UpdateComposedLooksIncludeInPackage()
	{
		ULS.SendTraceTag(4244560u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "SmallBusinessWebsiteFeatureHandler: Set composed looks IncludeInPackage to false so that it won't be exported by default.");
		SPList catalog = web.GetCatalog(SPListTemplateType.DesignCatalog);
		if (catalog == null)
		{
			return;
		}
		List<SPListItem> list = catalog.Items.Cast<SPListItem>().ToList();
		foreach (SPListItem item in list)
		{
			item[FieldId.SBWIncludeInPackage] = false;
			item.SystemUpdate();
		}
	}

	internal void AddInstalledDesignsToThemesFolder()
	{
		SPFolder folder = web.GetFolder(SPUrlUtility.CombineUrl(web.ServerRelativeUrl, "_themes"));
		if (folder.Exists && !folder.SubFolders["Installed Designs"].Exists)
		{
			folder.SubFolders.Add("Installed Designs");
		}
		ULS.SendTraceTag(4244561u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "SmallBusinessWebsiteFeatureHandler: Upgrader - InstalledDesigns was added to themes folder.");
	}

	internal void DeleteEmptyGuidFolder()
	{
		List<string> librariesToExportList = PackagingContextData.LibrariesToExportList;
		librariesToExportList.Remove("SiteAssets");
		foreach (string item in librariesToExportList)
		{
			string text = CommonUtilities.ConcatUrls(item, "Installed Designs", Guid.Empty.ToString("D"), "v1.0");
			ULS.SendTraceTag(4244562u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "SmallBusinessWebsiteFeatureHandler: Upgrade - Deleting empty guid folder at '{0}'.", text);
			SPFolder folder = web.GetFolder(text);
			if (folder.Exists)
			{
				DesignPackageUtilities.DeletePackageFolder(folder);
				continue;
			}
			ULS.SendTraceTag(4244563u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.VerboseEx, "SmallBusinessWebsiteFeatureHandler: Upgrade - Folder '{0}' not found. Skipping folder deletion.", text);
		}
	}

	internal void EnableSimpleFileSharing()
	{
		web.CustomUploadPage = CommonUtilities.ConcatUrls("/", SPUtility.ContextLayoutsFolder, "publicsitesupload.aspx");
		if (web.AnonymousState == SPWeb.WebAnonymousState.On && web.AnonymousPermMask64 != SmallBusinessWebsiteFeature.PublicSitesAnonymousRightsMask)
		{
			web.AnonymousPermMask64 = SmallBusinessWebsiteFeature.PublicSitesAnonymousRightsMask;
		}
		if (web.AllProperties.ContainsKey("_PublicSitesUpgraderExecutedUpgrades"))
		{
			web.AllProperties.Remove("_PublicSitesUpgraderExecutedUpgrades");
		}
	}

	internal void EnableEventReceiver()
	{
		SmallBusinessEventReceiver.Register(web);
	}

	internal void ActivateSecondPhaseFeature()
	{
		site.Features.Add(FeatureIds.SmallBusinessWebsiteSecondPhase);
	}

	internal void UpdateWeb()
	{
		if (web != null)
		{
			web.Update();
		}
	}
}
