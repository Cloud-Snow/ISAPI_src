using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.WebServices;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ComponentRibbonHelper : WebControl
{
	[DataContract]
	internal class PageFieldsGalleryButtonInfo
	{
		[DataMember]
		internal string buttonLabelText;
	}

	[DataContract]
	internal class PageFieldsGalleryButtonList
	{
		[DataMember]
		internal List<PageFieldsGalleryButtonInfo> buttonInfoList = new List<PageFieldsGalleryButtonInfo>();
	}

	[DataContract]
	internal class WebPartsGalleryButtonInfo
	{
		[DataMember]
		internal string buttonLabelText;

		[DataMember]
		internal string buttonValue;

		[DataMember]
		internal string buttonGroupName;

		[DataMember]
		internal string buttonIcon;
	}

	[DataContract]
	internal class SiteElementsGalleryButtonInfo
	{
		[DataMember]
		internal string buttonLabelText;

		[DataMember]
		internal string buttonValue;
	}

	[DataContract]
	internal class WebPartsGalleryButtonList
	{
		[DataMember]
		internal List<WebPartsGalleryButtonInfo> buttonInfoList = new List<WebPartsGalleryButtonInfo>();
	}

	[DataContract]
	internal class SiteElementsGalleryButtonList
	{
		[DataMember]
		internal List<SiteElementsGalleryButtonInfo> buttonInfoList = new List<SiteElementsGalleryButtonInfo>();
	}

	private const string RibbonDesignTabId = "Ribbon.HtmlDesignTab";

	private const string RibbonDisplayTemplatesDesignTabId = "Ribbon.HtmlDisplayTemplatesTab";

	private static string designScriptLoadingScript;

	private static string designScriptLoadingScriptKey = "DesignScriptLoadingScriptKey";

	private static string DesignScriptLoadingScript
	{
		get
		{
			if (designScriptLoadingScript == null)
			{
				string scriptInfoList = "\r\n[['SP.js', 'SP', true],\r\n ['SP.Ribbon.js', 'SP.Ribbon', true],\r\n ['SP.UI.Rte.js', 'SP.UI.RTE', true],\r\n ['SP.Publishing.Resources.resx', 'SP.Publishing.Resources', false],\r\n ['SP.UI.Pub.HtmlDesign.js', 'Pub.HtmlDesign', true]]";
				designScriptLoadingScript = PublishingRibbon.GetScriptLoadingScriptCode("EnsureDesignScripts", scriptInfoList, "PublishingRibbonUpdateRibbon");
			}
			return designScriptLoadingScript;
		}
	}

	private void MakeRibbonVisible()
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null)
		{
			current.CommandUIVisible = true;
			current.MakeTabAvailable("Ribbon.HtmlDesignTab");
			current.SetInitialTabId("Ribbon.HtmlDesignTab", "WSSPageStateVisibilityContext");
			current.Minimized = false;
			current.ServerRendered = true;
			current.Visible = true;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		MakeRibbonVisible();
	}

	private static WebPartsGalleryButtonList GetWebPartsGalleryButtonList()
	{
		SPWeb web = SPContext.Current.Web;
		SPList catalog = web.GetCatalog(SPListTemplateType.WebPartCatalog);
		SPQuery sPQuery = new SPQuery();
		sPQuery.RowLimit = 0u;
		sPQuery.ViewFields = string.Format(CultureInfo.InvariantCulture, "<FieldRef Name='Title'/><FieldRef Name='WebPartPartImageLarge'/><FieldRef Name='{0}'/>", new object[1] { "Group" });
		sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "<Where><And><Neq><FieldRef Name='{0}'/><Value Type='Text'>{1}</Value></Neq><Neq><FieldRef Name='{0}'/><Value Type='Text'>{2}</Value></Neq></And></Where><OrderBy><FieldRef Name='{0}'/></OrderBy>", new object[3] { "Group", "$Resources:core,AuthoringWebPartGroup;", "$Resources:core,ContentRollupWebPartGroup;" });
		SPListItemCollection items = catalog.GetItems(sPQuery);
		WebPartsGalleryButtonList webPartsGalleryButtonList = new WebPartsGalleryButtonList();
		foreach (SPListItem item in items)
		{
			WebPartsGalleryButtonInfo webPartsGalleryButtonInfo = new WebPartsGalleryButtonInfo();
			string text = item["Group"] as string;
			if (text == null)
			{
				text = string.Empty;
			}
			string title = item.Title;
			webPartsGalleryButtonInfo.buttonGroupName = Resources.GetStringExViaSPUtility(text);
			webPartsGalleryButtonInfo.buttonLabelText = Resources.GetStringExViaSPUtility(title);
			webPartsGalleryButtonInfo.buttonValue = item.Url;
			webPartsGalleryButtonInfo.buttonIcon = (string)item["WebPartPartImageLarge"];
			webPartsGalleryButtonList.buttonInfoList.Add(webPartsGalleryButtonInfo);
		}
		return webPartsGalleryButtonList;
	}

	private static SiteElementsGalleryButtonList GetSiteElementGalleryButtonList()
	{
		SiteElementsGalleryButtonList siteElementsGalleryButtonList = new SiteElementsGalleryButtonList();
		if (!CommonUtilities.TryGetListByUrl(SPContext.Current.Web, "Site Elements", out var list))
		{
			ULS.SendTraceTag(2373842u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Snippets Gallery - Site elements list could not be found");
			return siteElementsGalleryButtonList;
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<FieldRef Name='Title'/>";
		sPQuery.ViewFields = string.Format(CultureInfo.InvariantCulture, "<FieldRef ID='{0}'/><FieldRef ID='{1}'/>", new object[2]
		{
			SPBuiltInFieldId.Title,
			FieldId.SBWSiteElementDisplayName
		});
		sPQuery.ViewFieldsOnly = true;
		sPQuery.RowLimit = 0u;
		SPListItemCollection items = list.GetItems(sPQuery);
		foreach (SPListItem item in items)
		{
			SiteElementsGalleryButtonInfo siteElementsGalleryButtonInfo = new SiteElementsGalleryButtonInfo();
			siteElementsGalleryButtonInfo.buttonLabelText = (string)item[FieldId.SBWSiteElementDisplayName];
			siteElementsGalleryButtonInfo.buttonValue = (string)item[SPBuiltInFieldId.Title];
			siteElementsGalleryButtonList.buttonInfoList.Add(siteElementsGalleryButtonInfo);
		}
		return siteElementsGalleryButtonList;
	}

	internal static PageFieldsGalleryButtonList GetPageFieldsGalleryButtonListForContentTypeId(SPContentTypeId contentTypeId)
	{
		CommonUtilities.ConfirmNotNull(contentTypeId, "contentTypeId");
		PageFieldsGalleryButtonList pageFieldsGalleryButtonList = new PageFieldsGalleryButtonList();
		SPWeb web = SPContext.Current.Web;
		SPContentTypeCollection contentTypes = web.ContentTypes;
		if (contentTypes == null)
		{
			ULS.SendTraceTag(262402u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ComponentConfigureControls: Failed to fetch the content types from the root web of the current SPSite.");
			throw new SPException(Resources.GetString("HtmlDesignFailedToFetchContentTypesFromRootWebError"));
		}
		SPContentType sPContentType = contentTypes[contentTypeId];
		if (sPContentType == null)
		{
			ULS.SendTraceTag(262403u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ComponentConfigureControls: The content type with Id={0} does not exist in the list of content types.", contentTypeId.ToString());
			throw new SPException(Resources.GetFormattedString("HtmlDesignContentTypeDoesNotExistError", contentTypeId.ToString()));
		}
		ArrayList arrayList = SharepointPublishingToolboxService.FilterOutPageFields(sPContentType, contentTypes);
		if (arrayList != null)
		{
			foreach (SPField item in arrayList)
			{
				if (!item.Hidden)
				{
					PageFieldsGalleryButtonInfo pageFieldsGalleryButtonInfo = new PageFieldsGalleryButtonInfo();
					string buttonLabelText = ((item.TitleResource != null) ? item.TitleResource.GetValueForUICulture(web.UICulture) : item.Title);
					pageFieldsGalleryButtonInfo.buttonLabelText = buttonLabelText;
					pageFieldsGalleryButtonList.buttonInfoList.Add(pageFieldsGalleryButtonInfo);
				}
			}
		}
		return pageFieldsGalleryButtonList;
	}

	private static WebPartsGalleryButtonList GetWebPartsGalleryButtonListForGroupName(string groupName)
	{
		SPWeb web = SPContext.Current.Web;
		SPList catalog = web.GetCatalog(SPListTemplateType.WebPartCatalog);
		SPQuery sPQuery = new SPQuery();
		sPQuery.RowLimit = 0u;
		sPQuery.ViewFields = string.Format(CultureInfo.InvariantCulture, "<FieldRef Name='Title'/><FieldRef Name='WebPartPartImageLarge'/><FieldRef Name='{0}'/>", new object[1] { "Group" });
		sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "<Where><Eq><FieldRef Name='{0}'/><Value Type='Text'>{1}</Value></Eq></Where><OrderBy><FieldRef Name='Title'/></OrderBy>", new object[2] { "Group", groupName });
		SPListItemCollection items = catalog.GetItems(sPQuery);
		WebPartsGalleryButtonList webPartsGalleryButtonList = new WebPartsGalleryButtonList();
		foreach (SPListItem item in items)
		{
			WebPartsGalleryButtonInfo webPartsGalleryButtonInfo = new WebPartsGalleryButtonInfo();
			webPartsGalleryButtonInfo.buttonLabelText = Resources.GetStringExViaSPUtility(item.Title);
			webPartsGalleryButtonInfo.buttonValue = item.Url;
			webPartsGalleryButtonInfo.buttonIcon = (string)item["WebPartPartImageLarge"];
			webPartsGalleryButtonList.buttonInfoList.Add(webPartsGalleryButtonInfo);
		}
		return webPartsGalleryButtonList;
	}

	internal static ContentTypeIdFieldValue GetContentTypeFieldValue(string pathToPageLayout)
	{
		ContentTypeIdFieldValue contentTypeIdFieldValue = null;
		SPWeb web = SPContext.Current.Web;
		SPListItem sPListItem = null;
		try
		{
			sPListItem = web.GetListItem(pathToPageLayout);
		}
		catch
		{
			ULS.SendTraceTag(262404u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ComponentConfigureControls: The page {0} does not exist in the web {1}.", pathToPageLayout, web.Url);
			throw new SPException(Resources.GetFormattedString("HtmlDesignPageDoesNotExistInWebError", pathToPageLayout, web.Url));
		}
		try
		{
			return (ContentTypeIdFieldValue)sPListItem[FieldId.AssociatedContentType];
		}
		catch
		{
			ULS.SendTraceTag(262405u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ComponentConfigureControls: The field {0} does not exist in the list item {1}.", FieldId.AssociatedContentType, sPListItem.Url);
			throw new SPException(Resources.GetFormattedString("HtmlDesignAssociatedContentTypeFieldDoesNotExistError", FieldId.AssociatedContentType, sPListItem.Url));
		}
	}

	internal static bool IsPageLayout(string pathToPageLayout, out ContentTypeIdFieldValue associatedContentTypeFieldValue)
	{
		associatedContentTypeFieldValue = null;
		if (!string.IsNullOrEmpty(pathToPageLayout))
		{
			associatedContentTypeFieldValue = GetContentTypeFieldValue(pathToPageLayout);
		}
		if (associatedContentTypeFieldValue != null)
		{
			return !associatedContentTypeFieldValue.IsEmpty;
		}
		return false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		RegisterHtmlDesignerClientScript(Page);
		if (IsPageLayout(Page.Request.QueryString["Url"], out var associatedContentTypeFieldValue))
		{
			SPRibbon current = SPRibbon.GetCurrent(Page);
			if (current != null)
			{
				current.TrimById("Ribbon.HtmlDesignTab.Containers.CPH");
				current.TrimById("Ribbon.HtmlDesignTab.Brand");
				current.TrimById("Ribbon.HtmlDesignTab.Navigation");
				current.TrimById("Ribbon.HtmlDesignTab.Administration");
			}
			PageFieldsGalleryButtonList pageFieldsGalleryButtonListForContentTypeId = GetPageFieldsGalleryButtonListForContentTypeId(associatedContentTypeFieldValue.Id);
			PageFieldsGalleryButtonList pageFieldsGalleryButtonListForContentTypeId2 = GetPageFieldsGalleryButtonListForContentTypeId(ContentTypeId.Page);
			pageFieldsGalleryButtonListForContentTypeId.OutputJson(Page, "contenttypebuttonlist");
			pageFieldsGalleryButtonListForContentTypeId2.OutputJson(Page, "pagecontenttypebuttonlist");
		}
		else
		{
			SPRibbon current2 = SPRibbon.GetCurrent(Page);
			if (current2 != null)
			{
				current2.TrimById("Ribbon.HtmlDesignTab.PageFields");
				current2.TrimById("Ribbon.HtmlDesignTab.Containers.WebPartZone");
			}
		}
		WebPartsGalleryButtonList webPartsGalleryButtonListForGroupName = GetWebPartsGalleryButtonListForGroupName("$Resources:core,AuthoringWebPartGroup;");
		webPartsGalleryButtonListForGroupName.OutputJson(Page, "mediaandcontentbuttonlist");
		WebPartsGalleryButtonList webPartsGalleryButtonListForGroupName2 = GetWebPartsGalleryButtonListForGroupName("$Resources:core,ContentRollupWebPartGroup;");
		webPartsGalleryButtonListForGroupName2.OutputJson(Page, "contentrollupbuttonlist");
		WebPartsGalleryButtonList webPartsGalleryButtonList = GetWebPartsGalleryButtonList();
		webPartsGalleryButtonList.OutputJson(Page, "webpartsgallerybuttonlist");
		SiteElementsGalleryButtonList siteElementGalleryButtonList = GetSiteElementGalleryButtonList();
		siteElementGalleryButtonList.OutputJson(Page, "siteelementbuttonlist");
	}

	internal static void RegisterHtmlDesignerClientScript(Page page)
	{
		Dictionary<string, bool> dictionary = new Dictionary<string, bool>();
		dictionary.Add("SP.Ribbon.js", value: false);
		dictionary.Add("SP.UI.Rte.js", value: false);
		dictionary.Add("SP.Publishing.Resources.resx", value: false);
		dictionary.Add("SP.UI.Pub.HtmlDesign.js", value: false);
		Dictionary<string, bool> scriptList = dictionary;
		PublishingRibbon.RegisterScriptListEnsuringFunction(page);
		PublishingRibbon.RegisterFilesOnDemand(page, typeof(ComponentRibbonHelper), scriptList, designScriptLoadingScriptKey, DesignScriptLoadingScript);
	}
}
