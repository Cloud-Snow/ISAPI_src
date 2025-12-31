using System.Web.UI;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class DeployWebEcbMenu : DeployEcbMenu
{
	private const string WebMenuTemplate = "WebMenuTemplate";

	internal DeployWebEcbMenu(Control ownerControl, ObjectSerializer treeViewObject, DeployTreeNode treeNode, string menuPrefix)
		: base(ownerControl, treeViewObject, treeNode)
	{
		base.TemplateId = menuPrefix + "WebMenuTemplate";
	}

	protected override void setupTypeSpecificMenu()
	{
		base.setupTypeSpecificMenu();
	}
}
