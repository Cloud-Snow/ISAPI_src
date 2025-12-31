using System.Web.UI;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal class SmtGenericCallBackEcbMenu : SmtEcbMenu
{
	internal SmtGenericCallBackEcbMenu(Control namingContainer, ISmtPageControl smtPageControl, ObjectSerializer treeViewObject)
		: base(namingContainer, smtPageControl, treeViewObject)
	{
		base.TemplateId = "OLLoadingTemplate";
	}

	protected override void setupTypeSpecificMenu()
	{
		base.TokenNamesAndValues.Add("TEMPLATECLIENTID", base.Template.ClientID);
		base.TokenNamesAndValues.Add("MENUCLIENTID", ClientID);
	}
}
