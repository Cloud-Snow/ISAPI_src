using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal sealed class SmtEcbMenuFactory
{
	private SmtEcbMenuFactory()
	{
	}

	internal static SmtEcbMenu CreateSmtEcbMenu(Control ownerTreeView, ISmtPageControl smtPageControl, ObjectSerializer treeViewObject, ObjectSerializer treeViewObjectParent, string menuPrefix)
	{
		SmtEcbMenu smtEcbMenu = null;
		switch (treeViewObject.Type)
		{
		case "SPWeb":
			smtEcbMenu = new SmtWebEcbMenu(ownerTreeView, smtPageControl, treeViewObject, treeViewObjectParent, menuPrefix);
			smtEcbMenu.SetupMenuItems();
			break;
		case "Area":
			smtEcbMenu = new SmtWebEcbMenu(ownerTreeView, smtPageControl, treeViewObject, treeViewObjectParent, menuPrefix);
			smtEcbMenu.SetupMenuItems();
			break;
		case "SPList":
			smtEcbMenu = new SmtListEcbMenu(ownerTreeView, smtPageControl, treeViewObject, treeViewObjectParent, menuPrefix);
			smtEcbMenu.SetupMenuItems();
			break;
		case "SPFolder":
			try
			{
				SPFolder folder = treeViewObject.Folder;
				if (folder != null && folder.Exists)
				{
					SPList list;
					if (folder.Item != null)
					{
						smtEcbMenu = new SmtFolderEcbMenu(ownerTreeView, smtPageControl, treeViewObject, treeViewObjectParent, menuPrefix);
						smtEcbMenu.SetupMenuItems();
					}
					else if (CommonUtilities.TryGetListByUrl(folder.ParentWeb, folder.Url, out list))
					{
						ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(list);
						smtEcbMenu = new SmtListEcbMenu(ownerTreeView, smtPageControl, objectSerializer, ObjectSerializer.GetObjectSerializer(objectSerializer.Parent), menuPrefix);
						smtEcbMenu.SetupMenuItems();
					}
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(926442350u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "SmtEcbMenuFactory.CreateSmtEcbMenu - SPException thrown because Folder Object has no Item: {0}", ex.Message);
				smtEcbMenu = null;
			}
			break;
		case "SPListItem":
			smtEcbMenu = new SmtListItemEcbMenu(ownerTreeView, smtPageControl, treeViewObject, treeViewObjectParent, menuPrefix);
			smtEcbMenu.SetupMenuItems();
			break;
		case "SPFile":
			smtEcbMenu = new SmtFileEcbMenu(ownerTreeView, smtPageControl, treeViewObject, treeViewObjectParent, menuPrefix);
			smtEcbMenu.SetupMenuItems();
			break;
		}
		if (smtEcbMenu != null)
		{
			string text = (smtEcbMenu.ClientIdOverride = CommonUtilities.GetUniqueControlId("EcbEnabledTreeNode"));
			smtEcbMenu.AlignmentElementOverrideClientId = text + "_t";
			smtEcbMenu.Template.UseShortId = false;
		}
		return smtEcbMenu;
	}
}
