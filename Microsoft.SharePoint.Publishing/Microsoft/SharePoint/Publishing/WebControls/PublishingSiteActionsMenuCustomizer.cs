using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Adds custom actions for the Publishing feature to the Site Actions menu.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PublishingSiteActionsMenuCustomizer : WebControl
{
	private const string ConfigXmlFileName = "SiteAction";

	private XmlConsoleDataSource myDataSource;

	/// <summary>Creates an instance of the PublishingSiteActionsMenuCustomizer object.</summary>
	public PublishingSiteActionsMenuCustomizer()
	{
		if (!ConsoleVisibleUtilities.CanShowSiteActionsMenuItems)
		{
			Enabled = false;
			Visible = false;
			return;
		}
		base.Attributes.Add("ControlType", GetType().Name);
		myDataSource = new XmlConsoleDataSource();
		myDataSource.ConfigurationProvider = "SiteAction";
		myDataSource.IsBuiltInConfiguration = true;
	}

	internal void addChildrenRecursive(Control parentControl, IHierarchicalEnumerable myHE, ToolBarMenuButton siteActionMenu)
	{
		bool flag = SPContext.Current.Web.UIVersion == 3;
		foreach (object item in myHE)
		{
			IHierarchyData hierarchyData = myHE.GetHierarchyData(item);
			PublishingMenuItem publishingMenuItem = new PublishingMenuItem(hierarchyData as ConsoleHierarchyData, item);
			if ((flag && publishingMenuItem.UIVersion == 4) || (!flag && publishingMenuItem.UIVersion == 3))
			{
				continue;
			}
			if (hierarchyData.HasChildren)
			{
				SubMenuTemplate subMenuTemplate = new SubMenuTemplate();
				subMenuTemplate.Text = publishingMenuItem.DisplayText;
				subMenuTemplate.ID = publishingMenuItem.ID;
				subMenuTemplate.ImageUrl = publishingMenuItem.ImageUrl;
				subMenuTemplate.Sequence = publishingMenuItem.Sequence;
				subMenuTemplate.MenuGroupId = publishingMenuItem.MenuGroupId;
				subMenuTemplate.Description = publishingMenuItem.Description;
				if (publishingMenuItem.Enabled)
				{
					addChildrenRecursive(subMenuTemplate, hierarchyData.GetChildren(), siteActionMenu);
					parentControl.Controls.Add(subMenuTemplate);
					continue;
				}
				MenuItemTemplate menuItemTemplate = new MenuItemTemplate();
				menuItemTemplate.Text = publishingMenuItem.DisplayText;
				menuItemTemplate.ID = publishingMenuItem.ID;
				menuItemTemplate.ImageUrl = publishingMenuItem.ImageUrl;
				menuItemTemplate.Description = publishingMenuItem.Description;
				menuItemTemplate.Sequence = publishingMenuItem.Sequence;
				menuItemTemplate.MenuGroupId = publishingMenuItem.MenuGroupId;
				parentControl.Controls.Add(menuItemTemplate);
				siteActionMenu.MenuControl.DisabledMenuItems.Add(menuItemTemplate);
				continue;
			}
			if (publishingMenuItem.IsSeparator)
			{
				MenuSeparatorTemplate menuSeparatorTemplate = new MenuSeparatorTemplate();
				menuSeparatorTemplate.Sequence = publishingMenuItem.Sequence;
				parentControl.Controls.Add(menuSeparatorTemplate);
				continue;
			}
			MenuItemTemplate menuItemTemplate2;
			if (publishingMenuItem.ConfigMenu == ConfigMenuOptions.Add)
			{
				menuItemTemplate2 = new MenuItemTemplate();
			}
			else
			{
				MenuItemTemplate menuItemTemplate3 = siteActionMenu.GetMenuItem(publishingMenuItem.ChangedNodeID);
				if (menuItemTemplate3 == null)
				{
					ConsoleUtilities.ShowError(new SPException(), new ConsoleError(Resources.GetFormattedString("SpecifiedActionIdDoesNotExistError", publishingMenuItem.ChangedNodeID)));
					menuItemTemplate3 = new MenuItemTemplate();
				}
				if (publishingMenuItem.ConfigMenu == ConfigMenuOptions.Modify)
				{
					menuItemTemplate2 = menuItemTemplate3;
				}
				else
				{
					menuItemTemplate2 = new MenuItemTemplate();
					menuItemTemplate2.Visible = true;
					menuItemTemplate3.Visible = false;
				}
			}
			if (publishingMenuItem.ConfigMenu != ConfigMenuOptions.Delete)
			{
				bool flag2 = publishingMenuItem.ConfigMenu == ConfigMenuOptions.Replace;
				if (flag2 || !string.IsNullOrEmpty(publishingMenuItem.DisplayText))
				{
					menuItemTemplate2.Text = publishingMenuItem.DisplayText;
				}
				if (flag2 || !string.IsNullOrEmpty(publishingMenuItem.ID))
				{
					menuItemTemplate2.ID = publishingMenuItem.ID;
				}
				if (flag2 || !string.IsNullOrEmpty(publishingMenuItem.ImageUrl))
				{
					menuItemTemplate2.ImageUrl = publishingMenuItem.ImageUrl;
				}
				if (flag2 || !string.IsNullOrEmpty(publishingMenuItem.Description))
				{
					menuItemTemplate2.Description = publishingMenuItem.Description;
				}
				menuItemTemplate2.Sequence = publishingMenuItem.Sequence;
				menuItemTemplate2.MenuGroupId = publishingMenuItem.MenuGroupId;
				if (publishingMenuItem.ClientOnClickScript.Length != 0)
				{
					menuItemTemplate2.ClientOnClickScript = publishingMenuItem.ClientOnClickScript;
				}
				else if (!string.IsNullOrEmpty(publishingMenuItem.NavigateUrl))
				{
					menuItemTemplate2.ClientOnClickNavigateUrl = publishingMenuItem.NavigateUrl;
				}
				if (publishingMenuItem.ClientOnClickScript.ToUpperInvariant() == ConsoleUtilities.DeadLink.ToUpperInvariant())
				{
					publishingMenuItem.Enabled = false;
				}
				if (!publishingMenuItem.Enabled)
				{
					siteActionMenu.MenuControl.DisabledMenuItems.Add(menuItemTemplate2);
				}
			}
			if (publishingMenuItem.ConfigMenu == ConfigMenuOptions.Add || publishingMenuItem.ConfigMenu == ConfigMenuOptions.Replace)
			{
				parentControl.Controls.Add(menuItemTemplate2);
			}
		}
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		if (Enabled)
		{
			ToolBarMenuButton menuControl = ToolBarMenuButton.GetMenuControl(this);
			myDataSource.Page = menuControl.Page;
			Controls.Add(myDataSource);
			base.OnLoad(e);
			myDataSource.ForceInitLoad(e);
			if (Page.IsCallback)
			{
				OnPreRender(e);
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (!Enabled)
		{
			return;
		}
		if (myDataSource != null)
		{
			ToolBarMenuButton menuControl = ToolBarMenuButton.GetMenuControl(this);
			if (menuControl == null)
			{
				ULS.SendTraceTag(926442346u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "WSS Site Action Menu was not populated with Publishing Actions, because the menu was not found: {0}", CommonUtilities.CurrentUri.AbsoluteUri);
			}
			HierarchicalDataSourceView hierarchicalView = myDataSource.GetHierarchicalView("");
			IHierarchicalEnumerable myHE = hierarchicalView.Select();
			addChildrenRecursive(this, myHE, menuControl);
		}
		base.OnPreRender(e);
	}
}
