using System;
using System.Collections.Generic;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.WebControls;

internal class SortSelection
{
	private readonly Dictionary<string, Microsoft.Office.Server.Search.WebControls.SortSelectionField> sortSelectionFields = new Dictionary<string, Microsoft.Office.Server.Search.WebControls.SortSelectionField>();

	protected static Label CreateLabel(Microsoft.Office.Server.Search.LocStringId labelTextId, Microsoft.Office.Server.Search.LocStringId toolTipId, string cssClass)
	{
		string text = Microsoft.Office.Server.Search.StringResourceManager.GetString(labelTextId);
		string text2 = Microsoft.Office.Server.Search.StringResourceManager.GetString(toolTipId);
		Label label = new Label();
		label.Text = text;
		Label label2 = label;
		if (!string.IsNullOrEmpty(cssClass))
		{
			label2.CssClass = cssClass;
		}
		if (text2 != null)
		{
			label2.ToolTip = text2;
		}
		return label2;
	}

	public void AddToTable(Table sortingTable, ResultSorting resultSorting)
	{
		if (resultSorting == null)
		{
			return;
		}
		HorizontalAlign horizontalAlign = HorizontalAlign.Left;
		if (string.Compare(SPResource.GetString("AlignRight"), "Right", StringComparison.OrdinalIgnoreCase) == 0)
		{
			horizontalAlign = HorizontalAlign.Right;
		}
		TableHeaderRow tableHeaderRow = new TableHeaderRow();
		tableHeaderRow.HorizontalAlign = horizontalAlign;
		TableHeaderRow tableHeaderRow2 = tableHeaderRow;
		sortingTable.Rows.Add(tableHeaderRow2);
		TableHeaderCell tableHeaderCell = new TableHeaderCell();
		tableHeaderCell.Controls.Add(CreateLabel(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingEnableHeading, Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingEnableTooltip, null));
		tableHeaderRow2.Cells.Add(tableHeaderCell);
		tableHeaderCell = new TableHeaderCell();
		tableHeaderCell.Controls.Add(CreateLabel(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingDefaultHeading, Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingDefaultTooltip, null));
		tableHeaderRow2.Cells.Add(tableHeaderCell);
		tableHeaderCell = new TableHeaderCell();
		tableHeaderCell.Controls.Add(CreateLabel(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingLabelHeading, Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingLabelTooltip, null));
		tableHeaderRow2.Cells.Add(tableHeaderCell);
		tableHeaderCell = new TableHeaderCell();
		tableHeaderCell.Controls.Add(CreateLabel(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingDefaultDirectionHeading, Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingDefaultDirectionTooltip, null));
		tableHeaderRow2.Cells.Add(tableHeaderCell);
		tableHeaderCell = new TableHeaderCell();
		tableHeaderCell.Controls.Add(CreateLabel(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingIDHeading, Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingIDTooltip, null));
		tableHeaderRow2.Cells.Add(tableHeaderCell);
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		foreach (SortableField sortableField in resultSorting.SortableFields)
		{
			if (!dictionary.ContainsKey(sortableField.FieldID))
			{
				TableRow row = new TableRow();
				Microsoft.Office.Server.Search.WebControls.SortSelectionField sortSelectionField = new Microsoft.Office.Server.Search.WebControls.SortSelectionField();
				sortSelectionFields.Add(sortableField.FieldID, sortSelectionField);
				sortSelectionField.ApplyValues(sortableField);
				sortSelectionField.AddToRow(row);
				sortingTable.Rows.Add(row);
				dictionary.Add(sortableField.FieldID, sortableField.FieldID);
			}
		}
	}

	internal void ApplyValues(ResultSorting resultSorting)
	{
		if (resultSorting == null)
		{
			return;
		}
		foreach (SortableField sortableField in resultSorting.SortableFields)
		{
			sortSelectionFields[sortableField.FieldID]?.ApplyValues(sortableField);
		}
	}

	internal ResultSorting PopulateValues()
	{
		ResultSorting resultSorting = new ResultSorting();
		foreach (string key in sortSelectionFields.Keys)
		{
			Microsoft.Office.Server.Search.WebControls.SortSelectionField sortSelectionField = sortSelectionFields[key];
			if (sortSelectionField != null)
			{
				SortableField item = sortSelectionField.PopulateField();
				resultSorting.SortableFields.Add(item);
			}
		}
		EnsureHasDefault(resultSorting);
		return resultSorting;
	}

	private static void EnsureHasDefault(ResultSorting sorting)
	{
		if (sorting == null || sorting.SortableFields == null)
		{
			return;
		}
		SortableField sortableField = sorting.DefaultSortField();
		if (sortableField != null && sortableField.Display)
		{
			return;
		}
		bool isDefault = true;
		foreach (SortableField sortableField2 in sorting.SortableFields)
		{
			if (sortableField2.Display)
			{
				sortableField2.IsDefault = isDefault;
				isDefault = false;
			}
			else
			{
				sortableField2.IsDefault = false;
			}
		}
	}
}
