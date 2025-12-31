using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Designer(typeof(SiteElementControlDesigner))]
[ParseChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:SiteElementControl runat=\"server\"></{0}:SiteElementControl>")]
public sealed class SiteElementControl : RichHtmlField
{
	private enum SiteElementState
	{
		None,
		Edit,
		SaveAndStop,
		Save,
		StopEditing
	}

	private const string SiteElementStateFieldName = "SBWSiteElementState";

	private const string RegisterSiteElementStateEnum = "var SiteElementStateEnum = {\r\n                    None :        {value:0, name:'None'},\r\n                    Edit :        {value:1, name:'Edit'},\r\n                    SaveAndStop : {value:2, name:'SaveAndStop'},\r\n                    Save :        {value:3, name:'Save'},\r\n                    StopEditing : {value:4, name:'StopEditing'},\r\n                };";

	private const string IsSiteElementInEditMode = "function IsSiteElementInEditMode(siteElementStateValue) {\r\n                    switch (Number(siteElementStateValue))\r\n                    {\r\n                        case SiteElementStateEnum.Edit.value:\r\n                        case SiteElementStateEnum.Save.value:\r\n                            return true;\r\n                            break;\r\n                        default:\r\n                            return false;                                  \r\n                            break;\r\n                    }                    \r\n                } ";

	private const string SiteElementsListItemsKey = "RootSite-SiteElementsListItemsKey";

	private SPListItem listItem;

	private bool enableInputFieldLabels;

	private SPWeb web;

	private bool stopRendering;

	private bool keepInEditMode;

	[Category("Content")]
	public new string FieldName
	{
		get
		{
			return base.FieldName;
		}
		set
		{
			base.FieldName = value;
		}
	}

	public override SPField Field
	{
		get
		{
			if (ListItem == null)
			{
				return null;
			}
			return ListItem.Fields[FieldId.SBWSiteElementContents];
		}
	}

	public override object ItemFieldValue
	{
		get
		{
			if (ListItem == null)
			{
				return null;
			}
			return ListItem[FieldId.SBWSiteElementContents];
		}
		set
		{
			ListItem[FieldId.SBWSiteElementContents] = value;
			ListItem.Update();
		}
	}

	public override SPListItem ListItem
	{
		get
		{
			if (string.IsNullOrEmpty(FieldName))
			{
				return null;
			}
			if (listItem == null && ViewState[FieldName] is SPListItem sPListItem)
			{
				listItem = sPListItem;
			}
			return listItem;
		}
	}

	protected override bool IsEditMode => base.ControlMode == SPControlMode.Edit;

	protected override bool EnableInputFieldLabels => enableInputFieldLabels;

	internal override string AriaLabel => FieldName;

	public override string InputFieldLabel => FieldDisplayName;

	private string FieldDisplayName
	{
		get
		{
			if (ListItem == null)
			{
				return null;
			}
			return (string)ListItem[FieldId.SBWSiteElementDisplayName];
		}
	}

	internal static string SiteElementStateFieldValue
	{
		get
		{
			if (HttpContext.Current != null)
			{
				return HttpContext.Current.Request.Form["SBWSiteElementState"];
			}
			return string.Empty;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		if (stopRendering)
		{
			return;
		}
		if (string.IsNullOrEmpty(FieldName))
		{
			ULS.SendTraceTag(1976458u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Error: FieldName not set for SiteElementControl.");
			stopRendering = true;
			return;
		}
		InitWeb();
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		string url = publishingWeb.PagesList.RootFolder.Url;
		if (base.ItemContext == null || base.ItemContext.List == null || base.ItemContext.List.RootFolder == null || base.ItemContext.List.RootFolder.Url.IndexOf(url, StringComparison.OrdinalIgnoreCase) < 0)
		{
			ULS.SendTraceTag(4773960u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "SiteElementControl should not render for non custom pages. Current Context List Url: {0}. Expected List Url: {1}", base.ItemContext.List.RootFolder.Url, url);
			stopRendering = true;
		}
		else
		{
			InitControlState();
			InitListItem(IsEditMode);
			InitItemContext(ListItem);
			base.OnInit(e);
			ULS.SendTraceTag(1976459u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SiteElementControl '{0}'- OnInit() end.", FieldName);
		}
	}

	private void RegisterScripts()
	{
		string script = string.Format(CultureInfo.InvariantCulture, "function SetSiteElementStateInJavascript(siteElementState) {{\r\n                                    var siteElementStateControl = document.getElementById('{0}');\r\n                                    if (siteElementStateControl != null) \r\n                                        {{ siteElementStateControl.value = siteElementState.value; }}\r\n                                }};", new object[1] { "SBWSiteElementState" });
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, GetType(), "SetSiteElementStateInJavascript"))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "SetSiteElementStateInJavascript", script);
		}
		string script2 = string.Format(CultureInfo.InvariantCulture, "function GetSiteElementStateInJavascript() {{\r\n                                    var siteElementStateControl = document.getElementById('{0}');\r\n                                    if (siteElementStateControl != null) \r\n                                        return siteElementStateControl.value;\r\n                                    else \r\n                                        return {1};\r\n                                }};", new object[2] { "SBWSiteElementState", 0 });
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, GetType(), "GetSiteElementStateInJavascript"))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "GetSiteElementStateInJavascript", script2);
		}
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, GetType(), "var SiteElementStateEnum = {\r\n                    None :        {value:0, name:'None'},\r\n                    Edit :        {value:1, name:'Edit'},\r\n                    SaveAndStop : {value:2, name:'SaveAndStop'},\r\n                    Save :        {value:3, name:'Save'},\r\n                    StopEditing : {value:4, name:'StopEditing'},\r\n                };"))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "RegisterSiteElementStateEnum", "var SiteElementStateEnum = {\r\n                    None :        {value:0, name:'None'},\r\n                    Edit :        {value:1, name:'Edit'},\r\n                    SaveAndStop : {value:2, name:'SaveAndStop'},\r\n                    Save :        {value:3, name:'Save'},\r\n                    StopEditing : {value:4, name:'StopEditing'},\r\n                };");
		}
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, GetType(), "function IsSiteElementInEditMode(siteElementStateValue) {\r\n                    switch (Number(siteElementStateValue))\r\n                    {\r\n                        case SiteElementStateEnum.Edit.value:\r\n                        case SiteElementStateEnum.Save.value:\r\n                            return true;\r\n                            break;\r\n                        default:\r\n                            return false;                                  \r\n                            break;\r\n                    }                    \r\n                } "))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "IsSiteElementInEditMode", "function IsSiteElementInEditMode(siteElementStateValue) {\r\n                    switch (Number(siteElementStateValue))\r\n                    {\r\n                        case SiteElementStateEnum.Edit.value:\r\n                        case SiteElementStateEnum.Save.value:\r\n                            return true;\r\n                            break;\r\n                        default:\r\n                            return false;                                  \r\n                            break;\r\n                    }                    \r\n                } ");
		}
	}

	private void InitControlState()
	{
		base.ControlMode = SPControlMode.Display;
		if (!string.IsNullOrEmpty(SiteElementStateFieldValue) && TryParse(SiteElementStateFieldValue, out var e))
		{
			switch (e)
			{
			case SiteElementState.Edit:
			case SiteElementState.Save:
				base.ControlMode = SPControlMode.Edit;
				keepInEditMode = true;
				break;
			case SiteElementState.SaveAndStop:
				base.ControlMode = SPControlMode.Edit;
				keepInEditMode = false;
				break;
			case SiteElementState.StopEditing:
				base.ControlMode = SPControlMode.Display;
				keepInEditMode = false;
				break;
			}
		}
	}

	private static bool TryParse(string stringValue, out SiteElementState e)
	{
		if (int.TryParse(stringValue, out var result))
		{
			switch (result)
			{
			case 0:
				e = SiteElementState.None;
				return true;
			case 1:
				e = SiteElementState.Edit;
				return true;
			case 2:
				e = SiteElementState.SaveAndStop;
				return true;
			case 3:
				e = SiteElementState.Save;
				return true;
			case 4:
				e = SiteElementState.StopEditing;
				return true;
			}
		}
		e = SiteElementState.None;
		return false;
	}

	private void InitWeb()
	{
		if (SPContext.Current != null && SPContext.Current.Site != null)
		{
			web = SPContext.Current.Site.RootWeb;
		}
	}

	private void InitListItem(bool isEditMode)
	{
		if (TryGetSiteElementsListItems(isEditMode, out var items))
		{
			SPListItem itemByName = GetItemByName(FieldName, items);
			SetListItem(itemByName, items.List);
		}
	}

	private bool TryGetSiteElementsListItems(bool isEditMode, out SPListItemCollection items)
	{
		if (HttpContext.Current.Items["RootSite-SiteElementsListItemsKey"] is SPListItemCollection sPListItemCollection)
		{
			items = sPListItemCollection;
			return true;
		}
		if (CommonUtilities.TryGetListByUrl(web, "Site Elements", out var list))
		{
			SPListItemCollection allSiteElementsListItems = GetAllSiteElementsListItems(isEditMode, list);
			if (allSiteElementsListItems != null)
			{
				HttpContext.Current.Items["RootSite-SiteElementsListItemsKey"] = allSiteElementsListItems;
				items = allSiteElementsListItems;
				return true;
			}
		}
		items = null;
		return false;
	}

	private static SPListItem GetItemByName(string fieldName, SPListItemCollection listItems)
	{
		if (!string.IsNullOrEmpty(fieldName) && listItems != null && listItems.Count > 0)
		{
			foreach (SPListItem listItem in listItems)
			{
				if (fieldName.Equals((string)listItem[SPBuiltInFieldId.Title], StringComparison.OrdinalIgnoreCase))
				{
					return listItem;
				}
			}
		}
		return null;
	}

	private static SPListItemCollection GetAllSiteElementsListItems(bool isEditMode, SPList list)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = ContentIterator.ItemEnumerationOrderByIDDesc;
		if (!isEditMode)
		{
			sPQuery.ViewFields = string.Format(CultureInfo.InvariantCulture, "<FieldRef ID='{0}'/><FieldRef ID='{1}'/><FieldRef ID='{2}'/>", new object[3]
			{
				SPBuiltInFieldId.Title,
				FieldId.SBWSiteElementDisplayName,
				FieldId.SBWSiteElementContents
			});
			sPQuery.ViewFieldsOnly = true;
		}
		try
		{
			return list.GetItems(sPQuery);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1976462u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "An error has occured while attempting to get cached site elements - {0}", ex.ToString());
			return null;
		}
	}

	private void SetListItem(SPListItem value, SPList list)
	{
		if (value == null && IsEditMode)
		{
			SPListItem sPListItem = CreateNewSiteElementListItem(list);
			if (sPListItem != null)
			{
				value = sPListItem;
			}
		}
		if (value != null)
		{
			listItem = value;
			ViewState[FieldName] = listItem;
		}
	}

	private SPListItem CreateNewSiteElementListItem(SPList list)
	{
		try
		{
			SPListItem newSiteElement = list.Items.Add();
			CommonUtilities.SetTextFieldValue(newSiteElement, SPBuiltInFieldId.Title, FieldName);
			CommonUtilities.SetTextFieldValue(newSiteElement, FieldId.SBWSiteElementDisplayName, FieldName);
			CommonUtilities.SetTextFieldValue(newSiteElement, FieldId.SBWSiteElementContents, "<p></p>");
			CmsSecurityUtilities.RunWithAllowUnsafeUpdates(web, delegate
			{
				newSiteElement.Update();
			});
			ULS.SendTraceTag(1976460u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SiteElementControl '{0}' successfully created on demand.", FieldName);
			return newSiteElement;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1976461u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "An error has occured while attempting to create new list item for SiteElement control {0}. Exception: {1}", FieldName, ex.ToString());
			return null;
		}
	}

	private void InitItemContext(SPListItem item)
	{
		if (item != null)
		{
			SPList list = item.ListItems.List;
			base.ItemContext = SPContext.GetContext(HttpContext.Current, list.DefaultView.ID, list.ID, web);
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		if (!stopRendering)
		{
			base.OnLoad(e);
			if (base.ControlMode == SPControlMode.Edit)
			{
				enableInputFieldLabels = true;
			}
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		if (stopRendering)
		{
			return;
		}
		ULS.SendTraceTag(1976463u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SiteElementControl '{0}' OnPreRender() start.", FieldName);
		if (keepInEditMode)
		{
			SetRibbonForEdit();
			RegisterEditModeCss();
		}
		else
		{
			SetRibbonForReadOnly();
			if (PreviousControlMode == SPControlMode.Edit)
			{
				HttpUrlBuilder httpUrlBuilder = new HttpUrlBuilder(FriendlyUrlUtilities.GetCurrentFriendlyUrl());
				string url = httpUrlBuilder.ToString(HttpUrlEncoding.Uri);
				SPUtility.Redirect(url, SPRedirectFlags.DoNotEndResponse | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
				ULS.SendTraceTag(1976464u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SiteElementControl '{0}' OnPreRender() - Redirect to original request.", FieldName);
			}
		}
		SPPageContentManager.RegisterHiddenField(this, "SBWSiteElementState", string.IsNullOrEmpty(SiteElementStateFieldValue) ? 0.ToString(CultureInfo.InvariantCulture) : SiteElementStateFieldValue);
		RegisterScripts();
		base.OnPreRender(e);
	}

	private void SetRibbonForReadOnly()
	{
		SPRibbon.GetCurrent(Page)?.TrimById("Ribbon.DesignTab.Site.SiteElements");
	}

	private void SetRibbonForEdit()
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null && HttpContext.Current.User.Identity.IsAuthenticated)
		{
			current.TrimById("Ribbon.EditingTools.CPEditTab.EditAndCheckout.SaveEdit");
			current.TrimById("Ribbon.EditingTools.CPEditTab.EditAndCheckout.SaveAndPublish");
			current.TrimById("Ribbon.WikiPageTab");
		}
	}

	private static void RegisterEditModeCss()
	{
		string cssRef = SPUrlExpressionBuilder.EvaluateUrlExpression("~site/Style Library/~language/Themable/Core Styles/editmode15.css") as string;
		CssRegistration.Register(cssRef);
	}

	protected override void Render(HtmlTextWriter output)
	{
		if (!stopRendering)
		{
			if (FieldName.Equals("PageFooter", StringComparison.OrdinalIgnoreCase))
			{
				output.Write("<div id=\"footer\" class=\"noindex\">");
				base.Render(output);
				output.Write("</div>");
			}
			else
			{
				base.Render(output);
			}
		}
	}
}
