using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.DocumentManagement.MetadataNavigation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

public class PlvMenu : ViewSelectorMenu
{
	protected static MenuItemTemplate CreateConfigureSettingsMenuItem(string settingsUrl)
	{
		MenuItemTemplate menuItemTemplate = new MenuItemTemplate();
		menuItemTemplate.ID = "__DlcPlvConfigLink";
		menuItemTemplate.Text = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataNav_ConfigureViewsForThisLocation, CultureInfo.CurrentUICulture);
		menuItemTemplate.Description = "PLV_Desc";
		menuItemTemplate.MenuGroupId = 599;
		menuItemTemplate.ImageUrl = "/" + SPUtility.ContextLayoutsFolder + "/images/PLV_fldr.png";
		menuItemTemplate.ClientOnClickScript = string.Format(CultureInfo.InvariantCulture, "GoToPage(\"{0}\")", new object[1] { SPHttpUtility.EcmaScriptStringLiteralEncode(settingsUrl) });
		menuItemTemplate.Permissions = SPBasePermissions.AddListItems;
		menuItemTemplate.PermissionContext = PermissionContext.CurrentFolder;
		return menuItemTemplate;
	}

	protected void FilterViews()
	{
		MetadataNavigationContext current = MetadataNavigationContext.Current;
		foreach (Control control4 in base.MenuTemplateControl.Controls)
		{
			if (control4 is MenuItemTemplate { ClientOnClickNavigateUrl: var clientOnClickNavigateUrl } menuItemTemplate && !string.IsNullOrEmpty(clientOnClickNavigateUrl))
			{
				string viewUrl = clientOnClickNavigateUrl.Replace("\\'", "'");
				menuItemTemplate.ClientOnClickNavigateUrl = PerLocationViewManager.EnsureMdnLocationQueryParameters(viewUrl);
			}
		}
		string plvSettingsUrl = PerLocationViewManager.GetPlvSettingsUrl();
		if (!string.IsNullOrEmpty(plvSettingsUrl))
		{
			base.MenuTemplateControl.Controls.Add(CreateConfigureSettingsMenuItem(plvSettingsUrl));
		}
		NodeViewSettings selectedNodeViewSettings = current.SelectedNodeViewSettings;
		if (selectedNodeViewSettings == null)
		{
			return;
		}
		Guid defaultViewId = selectedNodeViewSettings.DefaultViewId;
		bool isRootLocation = selectedNodeViewSettings.ParentCollection.IsRootLocation;
		List<Control> list = new List<Control>();
		MenuItemTemplate menuItemTemplate2 = null;
		foreach (Control control5 in base.MenuTemplateControl.Controls)
		{
			if (!(control5 is MenuItemTemplate menuItemTemplate3))
			{
				continue;
			}
			bool flag = false;
			string iD = menuItemTemplate3.ID;
			if (string.IsNullOrEmpty(iD))
			{
				continue;
			}
			string[] array = iD.Split('.');
			string guid = array[array.Length - 1];
			Guid guid2 = StringUtility.ParseGuid(guid);
			if (guid2 != Guid.Empty)
			{
				if (defaultViewId == guid2)
				{
					menuItemTemplate2 = menuItemTemplate3;
				}
				if (selectedNodeViewSettings.Contains(guid2))
				{
					ConfiguredView configuredView = selectedNodeViewSettings[guid2];
					flag = configuredView.Index < 0;
				}
				else
				{
					flag = !isRootLocation;
				}
				if (flag)
				{
					list.Add(menuItemTemplate3);
				}
			}
		}
		foreach (Control item in list)
		{
			base.MenuTemplateControl.Controls.Remove(item);
		}
		if (menuItemTemplate2 == null)
		{
			return;
		}
		foreach (Control control6 in base.MenuTemplateControl.Controls)
		{
			if (control6 is MenuItemTemplate { MenuGroupId: 100 } menuItemTemplate4)
			{
				menuItemTemplate4.MenuGroupId = 300;
			}
		}
		menuItemTemplate2.MenuGroupId = 100;
		base.MenuTemplateControl.Controls.Remove(menuItemTemplate2);
		base.MenuTemplateControl.Controls.AddAt(0, menuItemTemplate2);
	}

	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		if (SPContext.Current.List == null || !PerLocationViewManager.IsPlvSupportedOnList(SPContext.Current.List))
		{
			return;
		}
		try
		{
			string text = HttpContext.Current.Request.QueryString["Source"];
			if (!string.IsNullOrEmpty(text))
			{
				Uri uri = new Uri(text);
				NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(uri.Query);
				MetadataNavigationContext.Current.SetNewContextLocation(SPContext.Current.Web, SPContext.Current.List, nameValueCollection["RootFolder"], nameValueCollection);
				FilterViews();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1714893432u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Exception in PLV menu filtering: {0}, stack (debug): {1}", ex.Message, string.Empty);
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.PlvMenu" /> object.</summary>
	public PlvMenu()
	{
	}
}
