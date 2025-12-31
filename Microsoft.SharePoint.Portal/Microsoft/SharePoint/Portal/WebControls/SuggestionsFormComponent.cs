using System;
using System.Security.Permissions;
using System.ServiceModel;
using System.Web;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SuggestionsFormComponent : FormComponent
{
	private const string RelatedItemsAssetPickerScript = "function RI_ShowRelatedItemsAssetPicker(sourceUrl, callback)\r\n            {\r\n                SP.SOD.executeFunc(\"assetpickers.js\", \"AssetPickerConfig\", function()\r\n\t            { \r\n                    var config = new AssetPickerConfig(\"RelatedItemsAPD\");\r\n                    config.ReturnCallback = function(assetUrl, assetText, config, asset)\r\n                    {\r\n                        if(callback)\r\n                        {\r\n                            if(asset)\r\n                            {\r\n                                callback(assetUrl);\r\n                            }\r\n                            callback(null);\r\n                        }\t\r\n                    };\r\n                    APD_LaunchAssetPicker(sourceUrl, \"RelatedItemsAPD\");\r\n                });\t\r\n            };\r\n            ExecuteOrDelayUntilScriptLoaded(function()\r\n            {\r\n                SP.UI.RelatedItems.ScriptApplicationManager.RelatedItemsPicker = RI_ShowRelatedItemsAssetPicker;\r\n            }, \"sp.ui.relateditems.js\");";

	private const string CBSClientType = "ContentSearchSuggestionsComponent";

	private const string OOBCBSClientTypePropertyName = "OOBCBSClientType";

	private ContentBySearchWebPart contentBySearchWebpart;

	public override bool ComponentRequiresPostback => false;

	private bool IsVisible()
	{
		SPList list = SPContext.Current.List;
		SPWebPartManager sPWebPartManager = WebPartManager.GetCurrentWebPartManager(Page) as SPWebPartManager;
		if (list != null)
		{
			bool flag = "1".Equals(SPRequestParameterUtility.GetValue<string>(Page.Request, "IsDlg"), StringComparison.OrdinalIgnoreCase);
			if ((list.BaseTemplate == SPListTemplateType.DocumentLibrary || list.BaseTemplate == SPListTemplateType.TasksWithTimelineAndHierarchy || list.BaseTemplate == SPListTemplateType.Tasks || list.BaseTemplate == SPListTemplateType.GanttTasks) && sPWebPartManager.DisplayMode == WebPartManager.BrowseDisplayMode && !flag)
			{
				return base.ControlMode == SPControlMode.Display;
			}
			return false;
		}
		return false;
	}

	[AspNetHostingPermission(SecurityAction.Demand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (IsVisible())
		{
			try
			{
				SearchServiceApplicationProxy searchServiceApplicationProxy = SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current) as SearchServiceApplicationProxy;
				if (searchServiceApplicationProxy != null)
				{
					contentBySearchWebpart = new ContentBySearchWebPart();
					contentBySearchWebpart.ChromeType = PartChromeType.None;
					Panel panel = new Panel();
					panel.CssClass = "ms-recommendations-panel";
					panel.Controls.Add(contentBySearchWebpart);
					Controls.Add(panel);
					InitCBSForRecsAndFillin();
				}
			}
			catch (SearchServiceNotFoundException)
			{
			}
			catch (SPEndpointAddressNotFoundException)
			{
			}
			catch (TimeoutException)
			{
			}
			catch (EndpointNotFoundException)
			{
			}
		}
		SPPageContentManager.RegisterStartupScript(this, typeof(SuggestionsFormComponent), "RelatedItemsAssetPickerScript", "function RI_ShowRelatedItemsAssetPicker(sourceUrl, callback)\r\n            {\r\n                SP.SOD.executeFunc(\"assetpickers.js\", \"AssetPickerConfig\", function()\r\n\t            { \r\n                    var config = new AssetPickerConfig(\"RelatedItemsAPD\");\r\n                    config.ReturnCallback = function(assetUrl, assetText, config, asset)\r\n                    {\r\n                        if(callback)\r\n                        {\r\n                            if(asset)\r\n                            {\r\n                                callback(assetUrl);\r\n                            }\r\n                            callback(null);\r\n                        }\t\r\n                    };\r\n                    APD_LaunchAssetPicker(sourceUrl, \"RelatedItemsAPD\");\r\n                });\t\r\n            };\r\n            ExecuteOrDelayUntilScriptLoaded(function()\r\n            {\r\n                SP.UI.RelatedItems.ScriptApplicationManager.RelatedItemsPicker = RI_ShowRelatedItemsAssetPicker;\r\n            }, \"sp.ui.relateditems.js\");");
		ScriptLink.RegisterOnDemand(Page, "assetpickers.js", localizable: false);
	}

	private void InitCBSForRecsAndFillin()
	{
		ScriptLink.RegisterOnDemand(Page, "SP.js", localizable: false);
		ScriptLink.RegisterOnDemand(Page, "callout.js", localizable: false);
		contentBySearchWebpart.BypassCBSFeatureCheck = true;
		contentBySearchWebpart.ShouldHideControlWhenEmpty = false;
		contentBySearchWebpart.ActiveDataProvider.QueryTemplate = null;
		contentBySearchWebpart.ActiveDataProvider.Properties["OOBCBSClientType"] = "ContentSearchSuggestionsComponent";
		contentBySearchWebpart.SelectedProperties = new string[6] { "ListItemID", "ListID", "FileExtension", "Path", "Author", "Title" };
		contentBySearchWebpart.RenderTemplateId = "~sitecollection/_catalogs/masterpage/Display Templates/System/Control_Recommendations.js";
		contentBySearchWebpart.ItemTemplateId = "~sitecollection/_catalogs/masterpage/Display Templates/System/Item_Recommendations.js";
		contentBySearchWebpart.ActiveDataProvider.Properties["RecsURL"] = "{Page}";
		contentBySearchWebpart.ActiveDataProvider.Properties["FillIn"] = "true";
		contentBySearchWebpart.ActiveDataProvider.AsynchronousResultRetrieval = true;
		contentBySearchWebpart.ActiveDataProvider.ScopeResultsToCurrentSite = true;
		contentBySearchWebpart.ActiveDataProvider.EnableInterleaving = false;
		contentBySearchWebpart.AlternateErrorMessage = StringResourceManager.GetString(LocStringId.SuggestionsFormComponent_AlternateErrorMessage_Text);
		contentBySearchWebpart.ActiveDataProvider.SourceID = "5C069288-1D17-454A-8AC6-9C642A065F48";
		contentBySearchWebpart.NumberOfItems = 5;
	}
}
