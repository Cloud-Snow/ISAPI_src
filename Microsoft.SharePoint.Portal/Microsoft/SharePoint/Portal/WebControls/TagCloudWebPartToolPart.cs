using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class TagCloudWebPartToolPart : ToolPart, INamingContainer
{
	private const string ToolPartQualifier = "TagCloudWebPartToolPart";

	private TagCloudWebPart m_tcwp;

	private HtmlSelect m_ddTagsBy;

	public TagCloudWebPartToolPart()
	{
	}

	protected override void OnInit(EventArgs e)
	{
		Title = StringResourceManager.GetString(LocStringId.TagCloudWebPart_ToolPart_Title);
		m_tcwp = base.ParentToolPane.SelectedWebPart as TagCloudWebPart;
		if (m_tcwp == null)
		{
			throw new WebPartPageUserException(StringResourceManager.GetString(LocStringId.TagCloudWebPart_ParentToolPane_Error));
		}
		base.OnInit(e);
	}

	protected override void OnLoad(EventArgs e)
	{
		if (Page.IsPostBack && !SPUtility.ValidateFormDigest())
		{
			throw new WebPartPageUserException(StringResourceManager.GetString(LocStringId.TATWebPart_InvalidCanary_Error));
		}
		base.OnLoad(e);
	}

	protected override void RenderContents(HtmlTextWriter htw)
	{
		base.RenderContents(htw);
	}

	[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	public override void ApplyChanges()
	{
		m_tcwp.UserScope = (TagCloudUserScope)m_ddTagsBy.SelectedIndex;
		base.ApplyChanges();
	}

	protected override void CreateChildControls()
	{
		CreateToolPartControls();
		base.CreateChildControls();
	}

	private static void AddTableRow(Table table, Control control)
	{
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		tableCell.Controls.Add(control);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
	}

	private void CreateToolPartControls()
	{
		Table table = new Table();
		table.CellPadding = 2;
		table.CellSpacing = 2;
		table.Style["border-collapse"] = "collapse";
		Label label = new Label();
		label.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.TagCloudWebPart_ToolPart_TagsByDropDown_Label));
		AddTableRow(table, label);
		m_ddTagsBy = new HtmlSelect();
		m_ddTagsBy.ID = "TagCloudWebPartToolPartTagsByDropDown";
		m_ddTagsBy.Items.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_ToolPart_TagsByDropDown_CurrentUser));
		m_ddTagsBy.Items.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_ToolPart_TagsByDropDown_Everyone));
		m_ddTagsBy.Items.Add(StringResourceManager.GetString(LocStringId.TagCloudWebPart_ToolPart_TagsByDropDown_UnderUrlEveryone));
		try
		{
			m_ddTagsBy.SelectedIndex = (int)m_tcwp.UserScope;
		}
		catch (ArgumentOutOfRangeException)
		{
			m_ddTagsBy.SelectedIndex = 0;
		}
		AddTableRow(table, m_ddTagsBy);
		Controls.Add(table);
	}
}
