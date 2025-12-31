using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is deprecated for Taxonomy Control")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ChoiceQueryControl : SimpleQueryControl
{
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (!Page.IsPostBack)
		{
			ExecuteQuery(string.Empty, string.Empty);
		}
		base.ColumnList.Visible = false;
	}

	protected override int IssueQuery(string searchString, string groupName, int pageIndex, int pageSize)
	{
		_ = (ChoiceEditor)((ChoiceDialog)base.PickerDialog).EditorControl;
		List<string> list = new List<string>();
		string[] array = list.ToArray();
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		DataColumn dataColumn = new DataColumn();
		dataColumn.DataType = typeof(string);
		dataColumn.ColumnName = "Value";
		dataTable.Columns.Add(dataColumn);
		string[] array2 = array;
		foreach (string value in array2)
		{
			DataRow dataRow = dataTable.NewRow();
			dataRow["Value"] = value;
			dataTable.Rows.Add(dataRow);
		}
		base.PickerDialog.Results = dataTable;
		if (dataTable.Rows.Count == 0)
		{
			if (string.IsNullOrEmpty(searchString))
			{
				base.PickerDialog.ErrorMessage = StringResourceManager.GetString(LocStringId.ChoiceListNoSearchResultErrorEmptySearch);
			}
			else
			{
				base.PickerDialog.ErrorMessage = StringResourceManager.GetString(LocStringId.ChoiceListNoSearchResultError);
			}
		}
		return dataTable.Rows.Count;
	}

	public override PickerEntity GetEntity(DataRow dr)
	{
		if (dr == null)
		{
			throw new ArgumentNullException("dr");
		}
		PickerEntity pickerEntity = new PickerEntity();
		pickerEntity.Key = (string)dr["Value"];
		pickerEntity.DisplayText = (string)dr["Value"];
		pickerEntity.IsResolved = true;
		pickerEntity.EntityData.Clear();
		return pickerEntity;
	}
}
