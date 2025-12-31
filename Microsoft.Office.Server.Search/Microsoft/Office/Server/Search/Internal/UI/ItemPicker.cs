using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web.Script.Serialization;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ItemPicker : LayoutsPageBase
{
	private const string resolveScriptName = "CallServer";

	protected ContentBySearchWebPart previewCBS;

	protected HiddenField QBConfigData;

	private CatalogItemPickerConfigData configData;

	protected Button OkButton;

	private JavaScriptSerializer jsSerializer;

	private JavaScriptSerializer JSSerializer
	{
		get
		{
			if (jsSerializer == null)
			{
				jsSerializer = new JavaScriptSerializer();
			}
			return jsSerializer;
		}
	}

	protected override SPBasePermissions RightsRequired => SPBasePermissions.Open;

	protected override void OnLoad(EventArgs e)
	{
		ScriptLink.RegisterOnDemand(Page, "SP.UI.Dialog.js", localizable: false);
		CssRegistration.Register("WebTaggingUI.css");
		ScriptLink.RegisterScriptAfterUI(Page, "ScriptResources.resx", localizable: false, defer: true);
		ScriptLink.RegisterOnDemand(Page, "SP.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "SP.UI.Rte.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "ScriptForWebTaggingUI.js", localizable: false);
		ScriptLink.RegisterScriptAfterUI(Page, "Srch.Resources.resx", localizable: false, defer: true);
		OkButton.Attributes.Add("onclick", "Search.Configuration.CatalogItemPicker.onPickerOKButtonClicked();return false;");
		PopulateConfigData();
		if (previewCBS != null)
		{
			previewCBS.SelectedPropertiesJson = "['Path','Title','ListItemID','LastModifiedTime','EditorOWSUSER']";
			previewCBS.ResultsPerPage = 50;
			previewCBS.ItemTemplateId = "~sitecollection/_catalogs/masterpage/Display Templates/System/Item_CatalogItemPicker.js";
			previewCBS.RenderTemplateId = "QBPreviewControlEx";
			previewCBS.ChromeType = PartChromeType.None;
			if (previewCBS.DataProvider != null)
			{
				previewCBS.DataProvider.ClientType = "SearchWebPartConfiguration";
				previewCBS.DataProvider.QueryTemplate = string.Empty;
			}
		}
		QBConfigData.Value = GetConfigDataJSON();
		base.OnLoad(e);
	}

	private void PopulateConfigData()
	{
		configData = new CatalogItemPickerConfigData();
		PopulateCatalogInfo();
	}

	private void PopulateCatalogInfo()
	{
		int num = 0;
		List<CatalogConnectionSettings> list = (List<CatalogConnectionSettings>)CatalogConnectionManager.ReadFromCachedPropertyBag();
		if (list != null && list.Count > 0)
		{
			num = list.Count;
		}
		configData.CatalogConfigInfo = new CatalogItemPickerCatalogData[num];
		CatalogItemPickerCatalogData catalogItemPickerCatalogData = new CatalogItemPickerCatalogData();
		for (int i = 0; i < num; i++)
		{
			CatalogConnectionSettings catalogConnectionSettings = list[i];
			catalogItemPickerCatalogData = new CatalogItemPickerCatalogData();
			catalogItemPickerCatalogData.CatalogName = catalogConnectionSettings.CatalogName;
			catalogItemPickerCatalogData.CatalogUrl = catalogConnectionSettings.CatalogUrl;
			catalogItemPickerCatalogData.CatalogSelectedProperties = catalogConnectionSettings.CatalogItemUrlRewriteTemplate;
			catalogItemPickerCatalogData.CatalogResultSource = catalogConnectionSettings.ResultSourceId.ToString("B", CultureInfo.InvariantCulture);
			configData.CatalogConfigInfo[i] = catalogItemPickerCatalogData;
		}
	}

	private string GetConfigDataJSON()
	{
		if (configData == null)
		{
			return string.Empty;
		}
		JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
		return javaScriptSerializer.Serialize(configData);
	}

	protected void OnOkClick(object sender, EventArgs e)
	{
	}
}
