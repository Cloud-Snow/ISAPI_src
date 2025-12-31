using System.Web.UI;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class KPIActionBarTemplate : ITemplate
{
	private KPIListWebPart kpiWebPart;

	private MenuTemplate toolBarNewKpiTemplate;

	private MenuTemplate toolBarActionsTemplate;

	private bool showOnlyProblems;

	private bool fullToolbar;

	public KPIActionBarTemplate(KPIListWebPart kpiWebPart, MenuTemplate toolBarNewKpiTemplate, MenuTemplate toolBarActionsTemplate, bool showOnlyProblems, bool fullToolbar)
	{
		this.kpiWebPart = kpiWebPart;
		this.toolBarNewKpiTemplate = toolBarNewKpiTemplate;
		this.toolBarActionsTemplate = toolBarActionsTemplate;
		this.fullToolbar = fullToolbar;
		this.showOnlyProblems = showOnlyProblems;
	}

	public void InstantiateIn(Control container)
	{
		if (fullToolbar)
		{
			string text = SPHttpUtility.UrlPathEncode(kpiWebPart.KpiList.RootFolder.ServerRelativeUrl, allowHashParameter: false) + "/NewForm.aspx?Source=" + SPHttpUtility.UrlKeyValueEncode(KPIHelper.GetSourceUrl(kpiWebPart.Page)) + "&RootFolder=" + SPHttpUtility.UrlKeyValueEncode(kpiWebPart.KpiList.RootFolder.Url) + "&ContentTypeId=";
			string value = text + "0x00A7470EADF4194e2e9ED1031B61DA088401";
			string value2 = text + "0x00A7470EADF4194e2e9ED1031B61DA088402";
			string value3 = text + "0x00A7470EADF4194e2e9ED1031B61DA088403";
			string value4 = text + "0x00A7470EADF4194e2e9ED1031B61DA088404";
			if (toolBarNewKpiTemplate != null)
			{
				Menu menu = new Menu(StringResourceManager.GetString(LocStringId.KpiListWebPart_ToolBar_Add_Text));
				menu.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "Kpi_New.gif");
				menu.MenuFormat = MenuFormat.ArrowAlwaysVisible;
				menu.Template = toolBarNewKpiTemplate;
				menu.TokenNamesAndValues.Add("AddNewSharePointKpiPage", value2);
				menu.TokenNamesAndValues.Add("AddNewExcelKpiPage", value3);
				menu.TokenNamesAndValues.Add("AddNewAsKpiPage", value4);
				menu.TokenNamesAndValues.Add("AddNewSimpleKpiPage", value);
				menu.ID = "AddNewKpiECB";
				menu.TabIndex = 0;
				container.Controls.Add(menu);
			}
			Menu menu2 = new Menu(StringResourceManager.GetString(LocStringId.KpiListWebPart_ToolBar_Actions_Text));
			menu2.MenuFormat = MenuFormat.ArrowAlwaysVisible;
			menu2.Template = toolBarActionsTemplate;
			menu2.ID = "KpiListActions";
			menu2.TabIndex = 0;
			container.Controls.Add(menu2);
		}
		Microsoft.SharePoint.WebControls.ToolBarButton toolBarButton = (Microsoft.SharePoint.WebControls.ToolBarButton)kpiWebPart.Page.LoadControl("/_controltemplates/ToolBarButton.ascx");
		string text2 = ((!showOnlyProblems) ? StringResourceManager.GetString(LocStringId.KpiListWebPart_ToolBar_ShowOnlyProblems_Text) : StringResourceManager.GetString(LocStringId.KpiListWebPart_ToolBar_ShowAllIndicators_Text));
		string text3 = StringResourceManager.GetString(LocStringId.KpiListWebPart_ToolBar_ShowAllIndicators_Text);
		string text4 = StringResourceManager.GetString(LocStringId.KpiListWebPart_ToolBar_ShowOnlyProblems_Text);
		toolBarButton.Text = text2;
		toolBarButton.ID = "ShowOnlyProblemsButton";
		toolBarButton.NavigateUrl = "javascript:{}";
		toolBarButton.OnClientClick = "javascript:ShowOnlyProblems( this, '" + text3 + "','" + text4 + "');";
		toolBarButton.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "Kpi_ShowProblems.gif");
		toolBarButton.TabIndex = 0;
		container.Controls.Add(toolBarButton);
	}
}
