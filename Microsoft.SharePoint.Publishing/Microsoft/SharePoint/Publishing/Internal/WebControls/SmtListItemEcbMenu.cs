using System;
using System.Text;
using System.Web.UI;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SmtListItemEcbMenu : SmtEcbMenu
{
	private const string ListItemMenuTemplate = "ListItemMenuTemplate";

	private const string ListItemDisplayPropertiesUrl = "ListItemDisplayPropertiesUrl";

	private const string ListItemEditPropertiesUrl = "ListItemEditPropertiesUrl";

	private const string ListItemPageSettingsUrl = "ListItemPageSettingsUrl";

	private const string ListItemNewPageUrl = "ListItemNewPageUrl";

	private const string ListItemManagePermsUrl = "ListItemManagePermsUrl";

	private const string ListItemVersionHistoryUrl = "ListItemVersionHistoryUrl";

	private const string VariationsPageBase = "VariationsPageBase";

	private const string Source = "Source";

	private const string CancelSourceParam = "CancelSourceParam";

	private const string CopyMoveErrorFlag = "CopyMoveErrorFlag";

	private const string RootFolder = "RootFolder";

	internal SmtListItemEcbMenu(Control ownerControl, ISmtPageControl smtPageControl, ObjectSerializer treeViewObject, ObjectSerializer treeViewObjectParent, string menuPrefix)
		: base(ownerControl, smtPageControl, treeViewObject, treeViewObjectParent)
	{
		base.TemplateId = menuPrefix + "ListItemMenuTemplate";
	}

	protected override void setupTypeSpecificMenu()
	{
		base.setupTypeSpecificMenu();
		string text = "false";
		SPListItem listItem = treeViewObject.ListItem;
		SPList parentList = listItem.ParentList;
		SPWeb parentWeb = parentList.ParentWeb;
		string serverRelativeUrl = parentWeb.ServerRelativeUrl;
		string pageUrl = CommonUtilities.ConcatUrls(serverRelativeUrl, listItem.Url);
		string serverRelativeFolderUrlFromServerRelativePageUrl = PublishingPage.getServerRelativeFolderUrlFromServerRelativePageUrl(pageUrl);
		text = ((treeViewObject.FileCheckedOutBy != null) ? "true" : "false");
		StringBuilder stringBuilder = new StringBuilder();
		base.TokenNamesAndValues.Add("ListItemEditPropertiesUrl", SmtUrlGenerator.GetListItemPropertiesLink(listItem));
		base.TokenNamesAndValues.Add("ListItemPageSettingsUrl", SmtUrlGenerator.GetListItemPropertiesLink(listItem));
		base.TokenNamesAndValues.Add("Source", SmtUrlGenerator.GetRedirectUrlLink());
		base.TokenNamesAndValues.Add("ListItemNewPageUrl", SmtUrlGenerator.GetCreatePublishingWebNewPageLink(serverRelativeUrl));
		base.TokenNamesAndValues.Add("ListItemManagePermsUrl", SmtUrlGenerator.GetListItemManagePermsLink(listItem));
		base.TokenNamesAndValues.Add("ListItemVersionHistoryUrl", SmtUrlGenerator.GetListItemVersionsPageLink(listItem));
		base.TokenNamesAndValues.Add("VariationsPageBase", "VariationsPageBase=" + treeViewObject.Id);
		base.TokenNamesAndValues.Add("ListItemDisplayPropertiesUrl", SmtUrlGenerator.GetListItemPropertiesLink(listItem, readOnlyView: true));
		base.TokenNamesAndValues.Add("CopyMoveErrorFlag", text);
		base.TokenNamesAndValues.Add("RootFolder", "RootFolder=" + serverRelativeFolderUrlFromServerRelativePageUrl);
		if (smtPageControl is SMObjectList { Purpose: "ViewRelated" } || parentList.BaseTemplate != SPListTemplateType.DocumentLibrary)
		{
			stringBuilder.Append("OLListItemViewRelated,");
		}
		if (!SmtUrlGenerator.IsPagesList(parentList))
		{
			stringBuilder.Append("OLItemNewVariationsPage,");
			stringBuilder.Append("OLListItemPageSettings,");
		}
		else
		{
			stringBuilder.Append("OLListItemEditProperties,");
			if (parentWeb != null && PublishingWeb.IsPublishingWeb(parentWeb))
			{
				PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(parentWeb);
				if (!publishingWeb.IsMarkedAsInVariationSourceHierarchy)
				{
					stringBuilder.Append("OLItemNewVariationsPage,");
				}
			}
		}
		if (!listItem.DoesUserHavePermissions(SPBasePermissions.EditListItems))
		{
			stringBuilder.Append("OLListItemEditProperties,");
		}
		else if (listItem.ParentList.ForceCheckout && !treeViewObject.IsCheckedOut)
		{
			stringBuilder.Append("OLListItemEditProperties,");
		}
		if (!listItem.DoesUserHavePermissions(SPBasePermissions.ViewListItems))
		{
			stringBuilder.Append("OLListItemViewProperties,");
		}
		if (!treeViewObject.DeleteAllowed(checkPermissions: true))
		{
			stringBuilder.Append("OLListItemDelete,OLListItemMove,");
		}
		if (!listItem.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
		{
			stringBuilder.Append("OLListItemManagePerms,");
		}
		string text2 = SmtEcbMenu.TrimEcbMenuDocumentOperations(treeViewObject.ListItem.File);
		if (!string.IsNullOrEmpty(text2))
		{
			stringBuilder.Append(text2);
			if (text2.LastIndexOf(",", StringComparison.OrdinalIgnoreCase) != checked(text2.Length - 1))
			{
				stringBuilder.Append(",");
			}
		}
		if (treeViewObject.IsCheckedOut || !treeViewObject.HasCheckedInVersions)
		{
			stringBuilder.Append("OLListItemCopy,OLListItemMove,");
		}
		else if (!listItem.DoesUserHavePermissions(SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ManagePermissions | SPBasePermissions.BrowseDirectories | SPBasePermissions.ManageWeb))
		{
			stringBuilder.Append("OLListItemMove,");
		}
		if (stringBuilder.Length > 0)
		{
			string text3 = stringBuilder.ToString().Trim();
			int length = (text3.EndsWith(",", StringComparison.OrdinalIgnoreCase) ? text3.LastIndexOf(",", StringComparison.OrdinalIgnoreCase) : text3.Length);
			string hiddenMenuItemIds = text3.Substring(0, length);
			base.HiddenMenuItemIds = hiddenMenuItemIds;
		}
	}
}
