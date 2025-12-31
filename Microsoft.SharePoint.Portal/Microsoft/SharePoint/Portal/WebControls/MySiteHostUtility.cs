using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class MySiteHostUtility
{
	internal static void PreventWebPartMenuDeletion(Menu menu)
	{
		if (menu != null)
		{
			MenuItem menuItem = menu.MenuItems.ItemFromID("MSOMenu_Delete");
			MenuItem menuItem2 = menu.MenuItems.ItemFromID("MSOMenu_Export");
			if (menuItem != null)
			{
				menuItem.Enabled = false;
			}
			if (menuItem2 != null)
			{
				menu.MenuItems.Remove(menuItem2);
			}
		}
	}
}
