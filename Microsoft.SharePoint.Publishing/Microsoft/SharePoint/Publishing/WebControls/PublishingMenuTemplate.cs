using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class PublishingMenuTemplate : MenuTemplate
{
	internal static void addChildrenRecursive(Control parentControl, IHierarchicalEnumerable myHE, Menu topMenu)
	{
		foreach (object item in myHE)
		{
			IHierarchyData hierarchyData = myHE.GetHierarchyData(item);
			PublishingMenuItem publishingMenuItem = new PublishingMenuItem(hierarchyData as ConsoleHierarchyData, item);
			if (hierarchyData.HasChildren)
			{
				SubMenuTemplate subMenuTemplate = new SubMenuTemplate();
				subMenuTemplate.Text = publishingMenuItem.DisplayText;
				subMenuTemplate.ID = publishingMenuItem.ID;
				if (publishingMenuItem.Enabled)
				{
					addChildrenRecursive(subMenuTemplate, hierarchyData.GetChildren(), topMenu);
					parentControl.Controls.Add(subMenuTemplate);
					continue;
				}
				MenuItemTemplate menuItemTemplate = new MenuItemTemplate();
				menuItemTemplate.Text = publishingMenuItem.DisplayText;
				menuItemTemplate.ID = publishingMenuItem.ID;
				menuItemTemplate.ImageUrl = publishingMenuItem.ImageUrl;
				menuItemTemplate.Title = publishingMenuItem.Title;
				parentControl.Controls.Add(menuItemTemplate);
				topMenu.DisabledMenuItems.Add(menuItemTemplate);
				continue;
			}
			if (publishingMenuItem.IsSeparator)
			{
				MenuSeparatorTemplate child = new MenuSeparatorTemplate();
				parentControl.Controls.Add(child);
				continue;
			}
			MenuItemTemplate menuItemTemplate2 = new MenuItemTemplate();
			menuItemTemplate2.Text = publishingMenuItem.DisplayText;
			menuItemTemplate2.ID = publishingMenuItem.ID;
			menuItemTemplate2.ImageUrl = publishingMenuItem.ImageUrl;
			menuItemTemplate2.Title = publishingMenuItem.Title;
			if (publishingMenuItem.ClientOnClickScript.Length != 0)
			{
				menuItemTemplate2.ClientOnClickScript = publishingMenuItem.ClientOnClickScript;
			}
			else
			{
				menuItemTemplate2.ClientOnClickNavigateUrl = publishingMenuItem.NavigateUrl;
			}
			if (publishingMenuItem.ClientOnClickScript.ToUpperInvariant() == ConsoleUtilities.DeadLink.ToUpperInvariant())
			{
				publishingMenuItem.Enabled = false;
			}
			if (!publishingMenuItem.Enabled)
			{
				topMenu.DisabledMenuItems.Add(menuItemTemplate2);
			}
			parentControl.Controls.Add(menuItemTemplate2);
		}
	}
}
