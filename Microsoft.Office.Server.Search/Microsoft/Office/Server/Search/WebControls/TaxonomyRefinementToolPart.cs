using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.RefinementUtilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TaxonomyRefinementToolPart : ScriptToolPart
{
	private Label _QueryGroupTargetMessage;

	private Label _TaxonomyRefinerMessage;

	private Label _NavigationNotEnabledMessage;

	private QueryGroupDropDown _QueryGroupDropDown;

	private DropDownList _TaxonomyRefinerNameDropDown;

	private DisplayTemplateDropDown _DisplayTemplateDropDown;

	private DisplayTemplateDropDown _ItemDisplayTemplateDropDown;

	private CheckBox _RenderCounts;

	private DropDownList _SortMode;

	private HtmlGenericControl querySection;

	private HtmlGenericControl presentationSection;

	private TaxonomyRefinementScriptWebPart webPart;

	private static string DefaultDisplayTemplateName => Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpDisplayTemplate_Default);

	private static string DefaultFilterDisplayTemplateName => Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpTaxonomyRefinementItem);

	public override string ToolPartQualifier
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return "TaxonomyRefinementToolPart";
		}
	}

	public TaxonomyRefinementToolPart()
	{
		Title = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpHeading);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void ApplyChanges()
	{
		EnsureChildControls();
		base.ApplyChanges();
		webPart.RenderTemplateId = _DisplayTemplateDropDown.SelectedValue;
		webPart.ItemTemplateId = _ItemDisplayTemplateDropDown.SelectedValue;
		webPart.TaxonomyRefinerName = _TaxonomyRefinerNameDropDown.SelectedValue;
		webPart.RenderCounts = _RenderCounts.Checked;
		if (!IsDesignTime())
		{
			_QueryGroupTargetMessage.Visible = false;
			if (string.IsNullOrEmpty(_QueryGroupDropDown.SelectedValue))
			{
				ShowError(_QueryGroupDropDown, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpErrorMessage_InvalidQueryGroupTarget));
			}
			webPart.QueryGroupName = _QueryGroupDropDown.SelectedValue;
		}
		else
		{
			webPart.QueryGroupName = QueryGroup.DefaultName;
		}
		if (Enum.TryParse<TaxonomyRefinementScriptWebPart.TaxonomyRefinementSortModes>(_SortMode.SelectedValue, ignoreCase: false, out var result))
		{
			TaxonomyRefinementScriptWebPart.TaxonomyRefinementSortModes taxonomyRefinementSortModes = result;
			if (taxonomyRefinementSortModes == TaxonomyRefinementScriptWebPart.TaxonomyRefinementSortModes.TermSet)
			{
				webPart._taxonomyRefinementSortMode = TaxonomyRefinementScriptWebPart.TaxonomyRefinementSortModes.TermSet;
			}
			else
			{
				webPart._taxonomyRefinementSortMode = TaxonomyRefinementScriptWebPart.TaxonomyRefinementSortModes.Frequency;
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		webPart = (TaxonomyRefinementScriptWebPart)base.ParentToolPane.SelectedWebPart;
		base.CreateChildControls();
		_NavigationNotEnabledMessage = new Label();
		_NavigationNotEnabledMessage.Visible = false;
		Controls.Add(_NavigationNotEnabledMessage);
		CreateQuerySectionControls();
		CreatePresentationSectionControls();
		PopulateControls();
	}

	private void CreateQuerySectionControls()
	{
		if (querySection == null)
		{
			querySection = CmsDataFormWebPart.CreateToolPartToggleSwitch(this, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpQuerySectionExpandTooltip), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpQuerySectionCollapseTooltip), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpQuerySectionTitle), ToolPartQualifier + "QuerySection", null, removeUserSectionTitleBorder: true);
			CmsDataFormWebPart.ApplyToolPartToggleSwitchStateField(querySection, ToolPartQualifier + "QuerySection", expandByDefault: true);
			Panel subSectionPanel = ScriptToolPart.GetSubSectionPanel();
			if (!IsDesignTime())
			{
				_QueryGroupDropDown = new QueryGroupDropDown();
				_QueryGroupDropDown.ID = ToolPartQualifier + "QueryGroupDropDown";
				_QueryGroupDropDown.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpGropuSelect_Tooltip);
				subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpGruopSelect_Label), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpGropuSelect_Tooltip), _QueryGroupDropDown));
				_QueryGroupTargetMessage = new Label();
				_QueryGroupTargetMessage.Visible = false;
				subSectionPanel.Controls.Add(_QueryGroupTargetMessage);
			}
			_TaxonomyRefinerNameDropDown = new DropDownList();
			_TaxonomyRefinerNameDropDown.ID = ToolPartQualifier + "TaxonomyRefinerNameDropDown";
			_TaxonomyRefinerNameDropDown.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpRefinementTargetMP_Tooltip);
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpRefinementTargetMP_Label), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpRefinementTargetMP_Tooltip), _TaxonomyRefinerNameDropDown));
			_TaxonomyRefinerMessage = new Label();
			_TaxonomyRefinerMessage.Visible = false;
			subSectionPanel.Controls.Add(_TaxonomyRefinerMessage);
			querySection.Controls.Add(subSectionPanel);
		}
	}

	private void CreatePresentationSectionControls()
	{
		if (presentationSection == null)
		{
			presentationSection = CmsDataFormWebPart.CreateToolPartToggleSwitch(this, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpPresentationSectionExpandTooltip), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpPresentationSectionCollapseTooltip), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpPresentationSectionTitle), ToolPartQualifier + "PresentationSection", null, removeUserSectionTitleBorder: true);
			CmsDataFormWebPart.ApplyToolPartToggleSwitchStateField(querySection, ToolPartQualifier + "PresentationSection", expandByDefault: true);
			Panel subSectionPanel = ScriptToolPart.GetSubSectionPanel();
			_SortMode = new DropDownList();
			_SortMode.ID = ToolPartQualifier + "SortOptionsDropDown";
			_SortMode.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpSortOption_Tooltip);
			_SortMode.Items.Add(new ListItem(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpSortOption_Frequency), TaxonomyRefinementScriptWebPart.TaxonomyRefinementSortModes.Frequency.ToString()));
			_SortMode.Items.Add(new ListItem(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpSortOption_TermSet), TaxonomyRefinementScriptWebPart.TaxonomyRefinementSortModes.TermSet.ToString()));
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpSortOption_Label), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpSortOption_Tooltip), _SortMode));
			_DisplayTemplateDropDown = new DisplayTemplateDropDown("TaxonomyRefinement", "Control");
			_DisplayTemplateDropDown.ID = ToolPartQualifier + "DisplayTemplateDropDown";
			_DisplayTemplateDropDown.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpDisplayTemplate_Tooltip);
			CreateDisplayStyleDropDown();
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpDisplayTemplate_Label), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpDisplayTemplate_Tooltip), _DisplayTemplateDropDown));
			_ItemDisplayTemplateDropDown = new DisplayTemplateDropDown("TaxonomyRefinement", "Filter");
			_ItemDisplayTemplateDropDown.ID = ToolPartQualifier + "ItemDisplayTemplateDropDown";
			_ItemDisplayTemplateDropDown.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpDisplayTemplateFilter_Tooltip);
			CreateFilterDisplayStyleDropDown();
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneProperty(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpDisplayTemplateFilter_Label), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpDisplayTemplateFilter_Tooltip), _ItemDisplayTemplateDropDown));
			_RenderCounts = new CheckBox();
			_RenderCounts.ID = ToolPartQualifier + "RenderCountsCheckbox";
			_RenderCounts.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpRenderCounts_Tooltip);
			_RenderCounts.Checked = webPart.RenderCounts;
			subSectionPanel.Controls.Add(ScriptToolPart.AddToolPaneCheckBox(_RenderCounts, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpRenderCounts_Label), Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpRenderCounts_Tooltip)));
			presentationSection.Controls.Add(subSectionPanel);
		}
	}

	private void CreateDisplayStyleDropDown()
	{
		string text = string.Empty;
		if (webPart != null && !string.IsNullOrEmpty(webPart.RenderTemplateId))
		{
			text = webPart.RenderTemplateId;
		}
		if (string.IsNullOrEmpty(text))
		{
			text = DefaultDisplayTemplateName;
		}
		_DisplayTemplateDropDown.FillTemplateDropDown(text);
		if (_DisplayTemplateDropDown.Items.Count == 0)
		{
			_DisplayTemplateDropDown.Items.Insert(0, new ListItem(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpDisplayTemplate_Default), DefaultDisplayTemplateName));
			_DisplayTemplateDropDown.SelectedValue = DefaultDisplayTemplateName;
		}
	}

	private void CreateFilterDisplayStyleDropDown()
	{
		string empty = string.Empty;
		empty = ((webPart == null || string.IsNullOrEmpty(webPart.ItemTemplateId)) ? DefaultFilterDisplayTemplateName : webPart.ItemTemplateId);
		_ItemDisplayTemplateDropDown.FillTemplateDropDown(empty);
		if (_ItemDisplayTemplateDropDown.Items.Count == 0)
		{
			_ItemDisplayTemplateDropDown.Items.Insert(0, new ListItem(Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpDisplayTemplate_Default), DefaultFilterDisplayTemplateName));
			_DisplayTemplateDropDown.SelectedValue = DefaultFilterDisplayTemplateName;
		}
	}

	private void PopulateControls()
	{
		if (!RefinementToolPartUtilities.IsManagedNavigationEnabledOnSPWeb())
		{
			_NavigationNotEnabledMessage.Text = SPHttpUtility.NoEncode("<span class=\"ms-ToolPaneError ms-ToolPaneBorder\">") + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpErrorMessage_NotOnNavigationSite) + SPHttpUtility.NoEncode("</span>");
			_NavigationNotEnabledMessage.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpErrorMessage_NotOnNavigationSite);
			_NavigationNotEnabledMessage.Visible = true;
		}
		if (!IsDesignTime() && !_QueryGroupDropDown.FillPageQueryGroups(webPart.QueryGroupName))
		{
			_QueryGroupTargetMessage.Text = SPHttpUtility.NoEncode("<span class=\"ms-ToolPaneError ms-ToolPaneBorder\">" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpErrorMessage_InvalidQueryGroupTarget) + "</span>");
			_QueryGroupTargetMessage.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpErrorMessage_InvalidQueryGroupTarget);
			_QueryGroupTargetMessage.Visible = true;
		}
		PopulateTaxonomyRefinerNameDropDownControl();
		_RenderCounts.Checked = webPart.RenderCounts;
		_SortMode.SelectedValue = webPart.SortMode;
	}

	private void PopulateTaxonomyRefinerNameDropDownControl()
	{
		Microsoft.Office.Server.Search.RefinementUtilities.ManagedPropertyInfoProvider managedPropertyInfoProvider = new Microsoft.Office.Server.Search.RefinementUtilities.ManagedPropertyInfoProvider();
		ListItem item = new ListItem("", "");
		_TaxonomyRefinerNameDropDown.Items.Add(item);
		int num = 1;
		bool flag = false;
		string taxonomyRefinerName = webPart.TaxonomyRefinerName;
		IEnumerable<ManagedPropertyInfo> enumerable = null;
		try
		{
			enumerable = managedPropertyInfoProvider.GetAllRefinableProperties(new Microsoft.Office.Server.Search.RefinementUtilities.SiteCollectionReference(SPContext.Current.Site.ID));
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2209561u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "TaxonomyRefinementToolPart::PopulateTaxonomyRefinerNameDropDownControl: Exception fetching refinable properties. Ex: {0} ", ex);
			DisplayTaxRefinerErrorMessageSearchUnavailable();
			return;
		}
		foreach (ManagedPropertyInfo item4 in enumerable)
		{
			if (item4.ManagedType == ManagedDataType.Text && item4.HasMultipleValues)
			{
				string name = item4.Name;
				ListItem item2 = new ListItem(name, name);
				_TaxonomyRefinerNameDropDown.Items.Add(item2);
				if (string.Compare(name, taxonomyRefinerName, StringComparison.OrdinalIgnoreCase) == 0)
				{
					_TaxonomyRefinerNameDropDown.SelectedIndex = num;
					flag = true;
				}
				num++;
			}
		}
		if (!string.IsNullOrWhiteSpace(webPart.TaxonomyRefinerName) && !flag)
		{
			ListItem item3 = new ListItem(webPart.TaxonomyRefinerName, webPart.TaxonomyRefinerName);
			_TaxonomyRefinerNameDropDown.Items.Insert(0, item3);
			_TaxonomyRefinerNameDropDown.SelectedIndex = 0;
			_TaxonomyRefinerMessage.Text = SPHttpUtility.NoEncode("<span class=\"ms-ToolPaneError ms-ToolPaneBorder\">") + string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpErrorMessage_InvalidRefiner), new object[1] { webPart.TaxonomyRefinerName }) + SPHttpUtility.NoEncode("</span>");
			_TaxonomyRefinerMessage.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpErrorMessage_InvalidRefiner);
			_TaxonomyRefinerMessage.Visible = true;
		}
	}

	private void DisplayTaxRefinerErrorMessageSearchUnavailable()
	{
		Microsoft.Office.Server.Search.LocStringId lsid;
		if (!string.IsNullOrWhiteSpace(webPart.TaxonomyRefinerName))
		{
			_TaxonomyRefinerNameDropDown.Items.Add(new ListItem(webPart.TaxonomyRefinerName));
			_TaxonomyRefinerNameDropDown.SelectedIndex = 1;
			lsid = Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpErrorMessage_NoSSATaxRefinerConfiguredYes;
		}
		else
		{
			lsid = Microsoft.Office.Server.Search.LocStringId.IB_TaxonomyRefinement_TpErrorMessage_NoSSATaxRefinerConfiguredNo;
		}
		_TaxonomyRefinerMessage.Text = SPHttpUtility.NoEncode("<span class=\"ms-ToolPaneError ms-ToolPaneBorder\">") + string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(lsid)) + SPHttpUtility.NoEncode("</span>");
		_TaxonomyRefinerMessage.ToolTip = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(lsid);
		_TaxonomyRefinerMessage.Visible = true;
	}
}
