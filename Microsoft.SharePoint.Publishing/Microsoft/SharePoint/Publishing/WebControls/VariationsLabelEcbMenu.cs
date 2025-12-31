using System;
using System.Collections;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>A sample UI control that shows how to connect to the control to display a drop-down menu of the Variation peer links to the current Page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Designer(typeof(HierarchicalDesigner))]
[Obsolete("Use of this control is not recommended - use the Variations Client Side OM instead", false)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class VariationsLabelEcbMenu : HierarchicalDataBoundControl
{
	private const string MenuId = "VariationFlagControlMenu";

	private const string MenuTemplateId = "VariationFlagControlMenuTemplate";

	private Microsoft.SharePoint.WebControls.Menu dropdownMenu;

	private MenuTemplate menuTemplate;

	private PublishingWeb currentArea;

	private bool cbmode;

	private string displayText;

	private ArrayList menuitems;

	private MenuFormat menufmt = MenuFormat.ArrowAlwaysVisible;

	private string hovercellactive;

	private string hovercellinactive;

	/// <summary>Boolean value that determines if the control should execute in ASP.NET Callback mode.</summary>
	public bool IsCallbackMode
	{
		get
		{
			return cbmode;
		}
		set
		{
			cbmode = value;
		}
	}

	/// <summary>Property that specifies the title that the menu displays.</summary>
	public string DisplayText
	{
		get
		{
			return displayText;
		}
		set
		{
			displayText = value;
		}
	}

	/// <summary>Gets or sets the menu format value for the VariationsLabelEcbMenu object.</summary>
	/// <returns>A value of the SharePoint.WebControls.MenuFormat enumeration that describes the menu format.</returns>
	public MenuFormat MenuFormat
	{
		get
		{
			return menufmt;
		}
		set
		{
			menufmt = value;
		}
	}

	/// <summary>Gets or sets the CSS class for styling an active cell on mouse hover.</summary>
	public string HoverCellActiveCssClass
	{
		get
		{
			if (!string.IsNullOrEmpty(hovercellactive))
			{
				return hovercellactive;
			}
			return "ms-menubuttonactivehover";
		}
		set
		{
			hovercellactive = value;
		}
	}

	/// <summary>Gets or sets the CSS class for styling an inactive cell on mouse hover.</summary>
	public string HoverCellInActiveCssClass
	{
		get
		{
			if (!string.IsNullOrEmpty(hovercellinactive))
			{
				return hovercellinactive;
			}
			return "ms-menubuttoninactivehover";
		}
		set
		{
			hovercellinactive = value;
		}
	}

	/// <summary>Constructor for the Label Menu control.</summary>
	public VariationsLabelEcbMenu()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void PerformDataBinding()
	{
		base.PerformDataBinding();
		if (!IsCallbackMode)
		{
			PopulateDataSource();
		}
		dropdownMenu.InitializeControlIds(NamingContainer);
	}

	private void PopulateDataSource()
	{
		if (!base.IsBoundUsingDataSourceID && DataSource == null)
		{
			return;
		}
		VariationHierarchicalDataSourceView variationHierarchicalDataSourceView = (VariationHierarchicalDataSourceView)GetData("DefaultView");
		if (variationHierarchicalDataSourceView != null)
		{
			IHierarchicalEnumerable hierarchicalEnumerable = variationHierarchicalDataSourceView.Select();
			int num = 0;
			foreach (object item in hierarchicalEnumerable)
			{
				IHierarchyData hierarchyData = hierarchicalEnumerable.GetHierarchyData(item);
				VariationLinkNode variationLinkNode = (VariationLinkNode)hierarchyData.Item;
				menuitems.Add(variationLinkNode);
				num = checked(num + 1);
				ULS.SendTraceTag(943289708u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "VariationsLabelEcbMenu.PerformDataBinding - added '{0}' to menuitems collection.", variationLinkNode.DisplayText);
			}
			if (num == 0)
			{
				dropdownMenu.Text = Resources.GetString("VariationNoPeers");
			}
			else
			{
				dropdownMenu.Text = currentArea.EvaluateLabelBasedOnLocation().DisplayName;
			}
			ULS.SendTraceTag(946759735u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "VariationsLabelEcbMenu.PopulateDataSource - number of items={0}", num);
		}
		else
		{
			ULS.SendTraceTag(946759736u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "VariationsLabelEcbMenu.PopulateDataSource - Missing data sourceview.");
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		EnsureChildControls();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		Visible = true;
		SPWeb web = SPContext.GetContext(HttpContext.Current).Web;
		currentArea = PublishingWeb.GetPublishingWeb(web);
		if (currentArea != null)
		{
			DataBind();
		}
		VariationLabel variationLabel = currentArea.EvaluateLabelBasedOnLocation();
		if (variationLabel != null)
		{
			dropdownMenu.Text = variationLabel.DisplayName;
		}
		else
		{
			Visible = false;
		}
	}

	private void CallbackMenuGenerationHandler(object sender, CallbackMenuGenerationEventArgs arguments)
	{
		PopulateDataSource();
		foreach (VariationLinkNode menuitem in menuitems)
		{
			MenuItemTemplate menuItemTemplate = new MenuItemTemplate(menuitem.DisplayText);
			menuItemTemplate.ClientOnClickNavigateUrl = menuitem.NavigateUrl;
			arguments.CallbackTemplate.Controls.Add(menuItemTemplate);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		if (Visible)
		{
			menuitems = new ArrayList();
			menuTemplate = new MenuTemplate();
			menuTemplate.ID = ID + "VariationFlagControlMenuTemplate";
			Controls.Add(menuTemplate);
			dropdownMenu = new Microsoft.SharePoint.WebControls.Menu();
			dropdownMenu.ID = ID + "VariationFlagControlMenu";
			dropdownMenu.Template = menuTemplate;
			dropdownMenu.MenuFormat = MenuFormat;
			dropdownMenu.Text = DisplayText;
			dropdownMenu.HoverCellActiveCssClass = HoverCellActiveCssClass;
			dropdownMenu.HoverCellInActiveCssClass = HoverCellInActiveCssClass;
			Controls.Add(dropdownMenu);
			if (IsCallbackMode)
			{
				dropdownMenu.CallbackMenuGeneration += CallbackMenuGenerationHandler;
			}
			base.ChildControlsCreated = true;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnDataBinding(EventArgs e)
	{
		base.OnDataBinding(e);
		ULS.SendTraceTag(947549296u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "VariationsLabelEcbMenu.OnDataBinding - executing.");
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnDataBound(EventArgs e)
	{
		base.OnDataBound(e);
		ULS.SendTraceTag(943289709u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "VariationsLabelEcbMenu.OnDataBound - executing.");
		Visible = false;
		if (!IsCallbackMode && (menuitems == null || menuitems.Count == 0))
		{
			return;
		}
		Visible = true;
		if (IsCallbackMode)
		{
			return;
		}
		foreach (VariationLinkNode menuitem in menuitems)
		{
			MenuItemTemplate menuItemTemplate = new MenuItemTemplate(menuitem.DisplayText);
			menuItemTemplate.ClientOnClickNavigateUrl = menuitem.NavigateUrl;
			menuTemplate.Controls.Add(menuItemTemplate);
			ULS.SendTraceTag(943289710u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "VariationsLabelEcbMenu.OnDataBound - added '{0}' to menu.", menuitem.DisplayText);
		}
		dropdownMenu.InitializeControlIds(NamingContainer);
	}
}
