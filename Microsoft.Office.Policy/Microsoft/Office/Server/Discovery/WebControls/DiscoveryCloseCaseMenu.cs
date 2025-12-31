using System;
using System.Globalization;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Discovery.WebControls;

public class DiscoveryCloseCaseMenu : WebControl
{
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		MenuItemTemplate menuItemTemplate = new MenuItemTemplate();
		menuItemTemplate.Text = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCaseClosureMenuText;", null, (uint)CultureInfo.CurrentUICulture.LCID);
		menuItemTemplate.Sequence = 1;
		menuItemTemplate.ClientOnClickScript = "SP.SOD.executeFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog.showModalDialog', function() { \r\n                var options = SP.UI.$create_DialogOptions();\r\n                options.height = 350;\r\n                options.width = 675;\r\n                options.url = \"" + SPUtility.GetWebLayoutsFolder(SPContext.Current.Web) + "CloseCase.aspx\";\r\n                SP.UI.ModalDialog.showModalDialog(options);\r\n                });";
		Controls.Add(menuItemTemplate);
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
	}
}
