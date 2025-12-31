using System;
using System.Text;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SmtFolderEcbMenu : SmtEcbMenu
{
	private const string FolderMenuTemplate = "FolderMenuTemplate";

	private const string FolderDisplayPropertiesUrl = "FolderDisplayPropertiesUrl";

	private const string FolderNewFolderUrl = "FolderNewFolderUrl";

	private const string FolderNewItemUrl = "FolderNewItemUrl";

	private const string FolderNewPageUrl = "FolderNewPageUrl";

	private const string FolderEditPropertiesUrl = "FolderEditPropertiesUrl";

	private const string FolderManagePermsUrl = "FolderManagePermsUrl";

	private const string FolderVersionHistoryUrl = "FolderVersionHistoryUrl";

	internal SmtFolderEcbMenu(Control ownerControl, ISmtPageControl smtPageControl, ObjectSerializer treeViewObject, ObjectSerializer treeViewObjectParent, string menuPrefix)
		: base(ownerControl, smtPageControl, treeViewObject, treeViewObjectParent)
	{
		base.TemplateId = menuPrefix + "FolderMenuTemplate";
	}

	protected override void setupTypeSpecificMenu()
	{
		if (!treeViewObject.DoesObjectExist)
		{
			return;
		}
		base.setupTypeSpecificMenu();
		SPFolder folder = treeViewObject.Folder;
		StringBuilder stringBuilder = new StringBuilder("OLFolderCheckIn,OLFolderCheckOut,OLFolderUndoCheckOut,OLFolderPublish,OLFolderUnPublish,OLFolderSubmitApproval");
		stringBuilder.Append(",");
		try
		{
			if (folder.Exists && (folder.Item != null || folder.ContainingDocumentLibrary != Guid.Empty))
			{
				SPListItem item = folder.Item;
				if (!item.DoesUserHavePermissions(SPBasePermissions.AddListItems))
				{
					stringBuilder.Append("OLFolderNewFolder,OLFolderNewItem,OLFolderNewPage,");
				}
				else
				{
					base.TokenNamesAndValues.Add("FolderNewFolderUrl", SmtUrlGenerator.GetFolderNewFolderLink(folder));
					if (SmtUrlGenerator.IsPagesFolder(folder))
					{
						stringBuilder.Append("OLFolderNewItem,");
						base.TokenNamesAndValues.Add("FolderNewPageUrl", SmtUrlGenerator.GetFolderNewPublishingPageLink(folder, folder.ParentWeb.ServerRelativeUrl));
					}
					else
					{
						stringBuilder.Append("OLFolderNewPage,");
						base.TokenNamesAndValues.Add("FolderNewItemUrl", SmtUrlGenerator.GetFolderNewItemLink(folder));
					}
				}
				if (!item.DoesUserHavePermissions(SPBasePermissions.DeleteListItems))
				{
					stringBuilder.Append("OLFolderDelete,");
				}
				if (!item.DoesUserHavePermissions(SPBasePermissions.ManagePermissions))
				{
					stringBuilder.Append("OLFolderManagePerms,");
				}
				else
				{
					string listItemManagePermsLink = SmtUrlGenerator.GetListItemManagePermsLink(folder.Item);
					if (!string.IsNullOrEmpty(listItemManagePermsLink))
					{
						base.TokenNamesAndValues.Add("FolderManagePermsUrl", listItemManagePermsLink);
					}
				}
				if (!item.DoesUserHavePermissions(SPBasePermissions.ViewVersions))
				{
					stringBuilder.Append("OLFolderVersionHistory,");
				}
				else
				{
					string listItemVersionsPageLink = SmtUrlGenerator.GetListItemVersionsPageLink(folder.Item);
					if (!string.IsNullOrEmpty(listItemVersionsPageLink))
					{
						base.TokenNamesAndValues.Add("FolderVersionHistoryUrl", listItemVersionsPageLink);
					}
				}
				if (!item.ParentList.EnableModeration || !item.DoesUserHavePermissions(SPBasePermissions.ApproveItems))
				{
					stringBuilder.Append("OLFolderSubmitApproval,OLFolderApprove,OLFolderDeny");
					stringBuilder.Append(",");
				}
				base.TokenNamesAndValues.Add("FolderEditPropertiesUrl", SmtUrlGenerator.GetFolderPropertiesLink(folder, readOnlyView: false));
				base.TokenNamesAndValues.Add("FolderDisplayPropertiesUrl", SmtUrlGenerator.GetFolderPropertiesLink(folder, readOnlyView: true));
				if (stringBuilder.Length > 0)
				{
					string text = stringBuilder.ToString().Trim();
					int length = (text.EndsWith(",", StringComparison.OrdinalIgnoreCase) ? text.LastIndexOf(",", StringComparison.OrdinalIgnoreCase) : text.Length);
					string hiddenMenuItemIds = text.Substring(0, length);
					base.HiddenMenuItemIds = hiddenMenuItemIds;
				}
			}
			else
			{
				base.HiddenMenuItemIds = "OLFolderCheckIn,OLFolderCheckOut,OLFolderUndoCheckOut,OLFolderPublish,OLFolderUnPublish,OLFolderSubmitApproval,OLFolderApprove,OLFolderDeny,OLFolderManagePerms,OLFolderVersionHistory";
				Enabled = false;
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(913799032u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "SmtFolderEcbMenu has a folder {0} with no item property - threw SPException {1}", folder.Name, ex.Message);
			base.HiddenMenuItemIds = "OLFolderCheckIn,OLFolderCheckOut,OLFolderUndoCheckOut,OLFolderPublish,OLFolderUnPublish,OLFolderSubmitApproval,OLFolderApprove,OLFolderDeny,OLFolderManagePerms,OLFolderVersionHistory";
			Enabled = false;
		}
	}
}
