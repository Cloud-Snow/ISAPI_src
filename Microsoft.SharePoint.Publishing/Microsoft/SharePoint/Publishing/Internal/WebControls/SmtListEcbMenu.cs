using System;
using System.Text;
using System.Web.UI;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SmtListEcbMenu : SmtEcbMenu
{
	private const string ListMenuTemplate = "ListMenuTemplate";

	private const string ListNewItemUrl = "ListNewItemUrl";

	private const string ListPropertiesUrl = "ListPropertiesUrl";

	private const string ListNewFolderUrl = "ListNewFolderUrl";

	private const string ListNewPageUrl = "ListNewPageUrl";

	private const string ListNewVariationUrl = "ListNewVariationUrl";

	private const string VariationsPageBase = "VariationsPageBase";

	internal SmtListEcbMenu(Control ownerControl, ISmtPageControl smtPageControl, ObjectSerializer treeViewObject, ObjectSerializer treeViewObjectParent, string menuPrefix)
		: base(ownerControl, smtPageControl, treeViewObject, treeViewObjectParent)
	{
		base.TemplateId = menuPrefix + "ListMenuTemplate";
	}

	protected override void setupTypeSpecificMenu()
	{
		if (!treeViewObject.DoesObjectExist)
		{
			return;
		}
		base.setupTypeSpecificMenu();
		string webServerRelativeUrl = treeViewObject.WebServerRelativeUrl;
		StringBuilder stringBuilder = new StringBuilder();
		ICachedList cachedListFromObjectSerializer = SmtUrlGenerator.GetCachedListFromObjectSerializer(treeViewObject);
		if (cachedListFromObjectSerializer == null)
		{
			return;
		}
		ICachedArea cachedArea = cachedListFromObjectSerializer.Parent as ICachedArea;
		if (cachedArea.PagesListId == cachedListFromObjectSerializer.UniqueId)
		{
			base.TokenNamesAndValues.Add("ListNewItemUrl", SmtUrlGenerator.GetCreatePublishingWebNewPageLink(webServerRelativeUrl));
		}
		else
		{
			string listNewItemLink = SmtUrlGenerator.GetListNewItemLink(treeViewObject);
			base.TokenNamesAndValues.Add("ListNewItemUrl", listNewItemLink);
			if (listNewItemLink.Contains(SmtUrlGenerator.UploadPageRelativeUrl))
			{
				base.TokenNamesAndValues.Remove("SourceParam");
				base.TokenNamesAndValues.Add("SourceParam", sourceAbsoluteParam);
			}
		}
		base.TokenNamesAndValues.Add("ListPropertiesUrl", SmtUrlGenerator.GetListPropertiesLink(cachedListFromObjectSerializer));
		base.TokenNamesAndValues.Add("ListNewFolderUrl", SmtUrlGenerator.GetListNewFolderLink(treeViewObject));
		base.TokenNamesAndValues.Add("ListNewPageUrl", SmtUrlGenerator.GetCreatePublishingWebNewPageLink(webServerRelativeUrl));
		base.TokenNamesAndValues.Add("ListNewVariationUrl", SmtUrlGenerator.GetCreateListVariationLink(treeViewObject.Web));
		base.TokenNamesAndValues.Add("VariationsPageBase", "VariationsPageBase=" + treeViewObject.Id);
		if (!cachedListFromObjectSerializer.UserHasRights(SPContext.Current.Web, SPBasePermissions.AddListItems))
		{
			stringBuilder.Append("OLListNewFolder,OLListNewItem,OLListNewPage,");
		}
		else
		{
			if (cachedArea.PagesListId != cachedListFromObjectSerializer.UniqueId)
			{
				stringBuilder.Append("OLListNewPage,");
			}
			else
			{
				stringBuilder.Append("OLListNewItem,");
			}
			if (!cachedListFromObjectSerializer.EnableFolderCreation)
			{
				stringBuilder.Append("OLListNewFolder,");
			}
		}
		if (!treeViewObject.DeleteAllowed(checkPermissions: true))
		{
			stringBuilder.Append("OLListDelete,");
		}
		if (SPContext.Current.Site.CompatibilityLevel >= 15 && (!cachedArea.IsMarkedAsInVariationSourceHierarchy || !MultiLingualResourceList.IsValidResourceList(cachedListFromObjectSerializer.BaseType, cachedListFromObjectSerializer.ListTemplateType)))
		{
			stringBuilder.Append("OLListNewVar,");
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
