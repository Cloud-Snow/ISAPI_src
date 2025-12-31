using System;
using System.Text;
using System.Web.UI;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SmtFileEcbMenu : SmtEcbMenu
{
	private const string ListItemMenuTemplate = "ListItemMenuTemplate";

	private const string ListItemDisplayPropertiesUrl = "ListItemDisplayPropertiesUrl";

	private const string ListItemEditPropertiesUrl = "ListItemEditPropertiesUrl";

	private const string ListItemNewPageUrl = "ListItemNewPageUrl";

	private const string ListItemManagePermsUrl = "ListItemManagePermsUrl";

	private const string ListItemVersionHistoryUrl = "ListItemVersionHistoryUrl";

	private const string ListItemPageSettingsUrl = "ListItemPageSettingsUrl";

	private const string Source = "Source";

	internal SmtFileEcbMenu(Control ownerControl, ISmtPageControl smtPageControl, ObjectSerializer treeViewObject, ObjectSerializer treeViewObjectParent, string menuPrefix)
		: base(ownerControl, smtPageControl, treeViewObject, treeViewObjectParent)
	{
		base.TemplateId = menuPrefix + "ListItemMenuTemplate";
	}

	protected override void setupTypeSpecificMenu()
	{
		base.setupTypeSpecificMenu();
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("OLListItemEditProperties,");
		stringBuilder.Append("OLListItemViewProperties,");
		stringBuilder.Append("OLListItemViewRelated,");
		stringBuilder.Append("OLItemNewVariationsPage,");
		bool flag = false;
		try
		{
			if (treeViewObject.File.Item == null)
			{
				flag = true;
			}
			else
			{
				base.TokenNamesAndValues.Add("ListItemManagePermsUrl", SmtUrlGenerator.GetListItemManagePermsLink(treeViewObject.File.Item));
				base.TokenNamesAndValues.Add("ListItemVersionHistoryUrl", SmtUrlGenerator.GetListItemVersionsPageLink(treeViewObject.File.Item));
				base.TokenNamesAndValues.Add("ListItemPageSettingsUrl", SmtUrlGenerator.GetListItemPropertiesLink(treeViewObject.File.Item));
			}
		}
		catch (SPException)
		{
			flag = true;
		}
		if (flag)
		{
			stringBuilder.Append("OLListItemVersionHistory, OLListItemManagePerms,OLListItemPageSettings,");
		}
		string value = SmtEcbMenu.TrimEcbMenuDocumentOperations(treeViewObject.File);
		if (!string.IsNullOrEmpty(value))
		{
			stringBuilder.Append(value);
		}
		if (treeViewObject.IsCheckedOut || !treeViewObject.HasCheckedInVersions)
		{
			stringBuilder.Append("OLListItemCopy,OLListItemMove,");
		}
		else if (!treeViewObject.DoesUserHaveThesePerms(SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ManagePermissions | SPBasePermissions.BrowseDirectories | SPBasePermissions.ManageWeb))
		{
			stringBuilder.Append("OLListItemMove,");
		}
		if (stringBuilder.Length > 0)
		{
			string text = stringBuilder.ToString().Trim();
			int length = (text.EndsWith(",", StringComparison.OrdinalIgnoreCase) ? text.LastIndexOf(",", StringComparison.OrdinalIgnoreCase) : text.Length);
			string hiddenMenuItemIds = text.Substring(0, length);
			base.HiddenMenuItemIds = hiddenMenuItemIds;
		}
	}
}
