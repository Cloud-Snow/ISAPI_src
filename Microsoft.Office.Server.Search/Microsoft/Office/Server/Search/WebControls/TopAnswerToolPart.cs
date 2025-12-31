using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class TopAnswerToolPart : SearchResultsBaseToolPart
{
	private TopFederatedResultsWebPart _SelectedWebpart;

	protected string _LocationSectionId;

	protected HtmlGenericControl _LocationSection;

	protected PrioritizedLocationPicker _LocationPicker;

	private string _InvalidTopAnswerWebpartError = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopAnswerToolPart_InvalidWebpart_Error);

	private string _LocationSectionLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SummaryResultsToolPart_LocationSection_Label);

	private string _LocationPickerLabel = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SummaryResultsToolPart_Location_Label);

	private string _ToolPartTitle = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopAnswerToolPart_Title_Label);

	protected override string ToolPartTitle => _ToolPartTitle;

	protected override string ToolPartQualifier => "TopAnswerResults";

	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		_SelectedWebpart = base.ParentToolPane.SelectedWebPart as TopFederatedResultsWebPart;
		if (_SelectedWebpart == null)
		{
			throw new WebPartPageUserException(_InvalidTopAnswerWebpartError);
		}
		base.OnInit(e);
	}

	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		ApplyStateField(_LocationSection, _LocationSectionId, isExpandedByDefault: true);
		base.OnPreRender(e);
	}

	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	public override void ApplyChanges()
	{
		ApplyLocationSectionChanges();
		base.ApplyChanges();
	}

	protected override void CreateChildControls()
	{
		CreateLocationSection();
		PopulateLocationSection();
		base.CreateChildControls();
	}

	protected virtual void CreateLocationSection()
	{
		Table table = SearchResultsBaseToolPart.CreateSectionTable();
		AddLocationSectionControls(table);
		_LocationSectionId = ToolPartQualifier + "_LocationSection";
		_LocationSection = SearchResultsBaseToolPart.CreateToolPartToggleSwitch(this, string.Format(_ExpandToggleSwitchTooltip, _LocationSectionLabel), string.Format(_CollapseToggleSwitchTooltip, _LocationSectionLabel), _LocationSectionLabel, _LocationSectionId, null);
		_LocationSection.Controls.Add(table);
	}

	/// <param name="SectionTable"></param>
	protected virtual void AddLocationSectionControls(Table SectionTable)
	{
		_LocationPicker = new PrioritizedLocationPicker();
		AddToolPaneControl(SectionTable, _LocationPickerLabel, _LocationPicker, ShowDottedLine: false);
	}

	protected virtual void PopulateLocationSection()
	{
		if (_LocationPicker == null)
		{
			ULS.SendTraceTag(1684944494u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, "_LocationPicker is null. Not populating the location section.");
		}
		else
		{
			_LocationPicker.LocationPriorityList = _SelectedWebpart.LocationPriorityList;
		}
	}

	protected virtual void ApplyLocationSectionChanges()
	{
		if (_LocationPicker != null)
		{
			_SelectedWebpart.LocationPriorityList = _LocationPicker.LocationPriorityList;
		}
	}

	public TopAnswerToolPart()
	{
	}
}
