using System.Web.UI;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal abstract class DeployEcbMenu : TreeViewEcbMenu
{
	private const string MenuItemSelect = "TVSelect";

	private const string MenuItemSelectTree = "TVSelectTree";

	private const string MenuItemUnselect = "TVUnselect";

	private const string MenuItemUnselectTree = "TVUnselectTree";

	protected DeployEcbMenu(Control ownerControl, ObjectSerializer treeViewObject, DeployTreeNode treeNode)
		: base(ownerControl, treeViewObject)
	{
		base.EnableTreeViewClickToOpen = true;
		switch (treeNode.SelectState)
		{
		case DeployTreeNodeSelectState.SelectedWithEntireSubtree:
			base.HiddenMenuItemIds = "TVSelect" + Menu.AttributeListDelimiter + "TVSelectTree" + Menu.AttributeListDelimiter + "TVUnselect";
			break;
		case DeployTreeNodeSelectState.SelectedWithNoChildrenSelected:
			base.HiddenMenuItemIds = "TVSelect" + Menu.AttributeListDelimiter + "TVSelectTree" + Menu.AttributeListDelimiter + "TVUnselectTree";
			break;
		case DeployTreeNodeSelectState.SelectedWithOneOrMoreChildrenSelected:
			base.HiddenMenuItemIds = "TVSelect" + Menu.AttributeListDelimiter + "TVSelectTree";
			break;
		case DeployTreeNodeSelectState.Unselected:
			base.HiddenMenuItemIds = "TVUnselect" + Menu.AttributeListDelimiter + "TVUnselectTree";
			break;
		case DeployTreeNodeSelectState.UnselectedWithOneOrMoreChildrenSelected:
			base.HiddenMenuItemIds = "TVUnselect";
			break;
		case DeployTreeNodeSelectState.SelectedViaAncestor:
			base.HiddenMenuItemIds = "TVSelect" + Menu.AttributeListDelimiter + "TVSelectTree";
			base.DisabledMenuItemIds = "TVUnselect" + Menu.AttributeListDelimiter + "TVUnselectTree";
			break;
		}
	}

	protected override void setupTypeSpecificMenu()
	{
	}
}
