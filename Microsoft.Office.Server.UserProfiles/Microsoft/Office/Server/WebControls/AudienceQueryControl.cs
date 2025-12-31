using System;
using System.Collections;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Provides a control to search global audiences, distribution lists, and SharePoint groups by audience name. This control works with the <see cref="T:Microsoft.Office.Server.WebControls.AudiencePickerDialog" /> control.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceQueryControl : SimpleQueryControl
{
	private string m_GroupName;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy CurrentUserProfileApplicationProxy
	{
		get
		{
			AudienceEditor audienceEditor = (AudienceEditor)base.PickerDialog.EditorControl;
			return audienceEditor.CurrentUserProfileApplicationProxy;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.WebControls.AudienceQueryControl" /> class.</summary>
	public AudienceQueryControl()
	{
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Load" /> event.</summary>
	/// <param name="e">The <see cref="E:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		base.SearchColumnNames.Clear();
		AudienceEditor.AudienceType types = ((AudiencePickerDialog)base.PickerDialog).Types;
		if ((types & AudienceEditor.AudienceType.GlobalAudience) > (AudienceEditor.AudienceType)0)
		{
			base.SearchColumnNames.Add(StringResourceManager.GetString("AudiencePickerRuleAudienceSearchOption"));
			m_GroupName = StringResourceManager.GetString("AudiencePickerRuleAudienceSearchOption");
		}
		if ((types & AudienceEditor.AudienceType.DL) > (AudienceEditor.AudienceType)0)
		{
			base.SearchColumnNames.Add(StringResourceManager.GetString("AudiencePickerDLSearchOption"));
			m_GroupName = StringResourceManager.GetString("AudiencePickerDLSearchOption");
		}
		if ((types & AudienceEditor.AudienceType.SharePointGroup) > (AudienceEditor.AudienceType)0)
		{
			base.SearchColumnNames.Add(StringResourceManager.GetString("AudiencePickerSPGroupSearchOption"));
			m_GroupName = StringResourceManager.GetString("AudiencePickerSPGroupSearchOption");
		}
		if (base.SearchColumnNames.Count == 1)
		{
			base.SearchColumnNames.Clear();
		}
	}

	/// <summary>Raises the <see cref="E:Sytem.Web.UI.Control.PreRender" /> event.</summary>
	/// <param name="e">The <see cref="E:System.EventArgs" /> object that contains the event class.</param>
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		string text = m_GroupName;
		if (base.SearchColumnNames.Count > 0)
		{
			text = (string)base.SearchColumnNames[0];
		}
		if (!Page.IsPostBack)
		{
			ExecuteQuery(text, string.Empty);
		}
		if (base.SearchColumnNames.Count == 0)
		{
			base.ColumnList.Visible = false;
		}
	}

	/// <summary>Uses the specified search string to query for an audience by name and returns paged results.</summary>
	/// <returns>The <see cref="T:System.Int32" /> object that represents the count of the items returned by the query.</returns>
	/// <param name="searchString">The <see cref="T:System.String" /> object that represents the audience name for which to search.</param>
	/// <param name="groupName">The <see cref="T:System.String" /> object that represents the name of the type of audience to search.</param>
	/// <param name="pageIndex">The <see cref="T:System.Int32" /> object that represents the page index number of the query results to return.</param>
	/// <param name="pageSize">The <see cref="T:System.Int32" /> object that represents the number of the query result items to return.</param>
	protected override int IssueQuery(string searchString, string groupName, int pageIndex, int pageSize)
	{
		int total = 0;
		DataTable dataTable = CreateDataTable();
		int num = pageIndex;
		checked
		{
			if (num > 0)
			{
				num--;
			}
			if (base.SearchColumnNames.Count == 0)
			{
				groupName = m_GroupName;
			}
			try
			{
				if (pageIndex <= 0)
				{
					throw new ArgumentOutOfRangeException("pageIndex");
				}
				SortedList sortedList = new SortedList();
				if (groupName.Equals(StringResourceManager.GetString("AudiencePickerRuleAudienceSearchOption")))
				{
					AudienceEditor.SearchAudienceAndDL(CurrentUserProfileApplicationProxy, searchString, AudienceEditor.AudienceType.GlobalAudience, num, pageSize, sortedList, out total);
				}
				else if (groupName.Equals(StringResourceManager.GetString("AudiencePickerDLSearchOption")))
				{
					AudienceEditor.SearchAudienceAndDL(CurrentUserProfileApplicationProxy, searchString, AudienceEditor.AudienceType.DL, num, pageSize, sortedList, out total);
				}
				else if (groupName.Equals(StringResourceManager.GetString("AudiencePickerSPGroupSearchOption")))
				{
					AudienceEditor.SearchSharePointGroup(searchString, exactMatchOnly: false, num, pageSize, sortedList, out total);
				}
				for (int i = 0; i < sortedList.Count; i++)
				{
					PickerEntity pickerEntity = (PickerEntity)sortedList.GetByIndex(i);
					DataRow dataRow = dataTable.NewRow();
					dataRow["Type"] = (string)pickerEntity.EntityData["Type"];
					dataRow["ID"] = pickerEntity.Key;
					dataRow["DisplayName"] = pickerEntity.DisplayText;
					dataRow["Description"] = (string)pickerEntity.EntityData["Description"];
					dataRow["MailNickname"] = (string)pickerEntity.EntityData["MailNickname"];
					dataRow["TotalMembers"] = (string)pickerEntity.EntityData["TotalMembers"];
					dataTable.Rows.Add(dataRow);
				}
				if (total == 0)
				{
					if (groupName.Equals(StringResourceManager.GetString("AudiencePickerDLSearchOption")))
					{
						base.PickerDialog.ErrorMessage = StringResourceManager.GetString("AudiencePickerNoSearchResultErrorDL");
					}
					else
					{
						base.PickerDialog.ErrorMessage = StringResourceManager.GetString("AudiencePickerNoSearchResultError");
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1869375595u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "AudienceQueryControl:IssueQuery(): Unknown Exception: {0}", new object[1] { ex }));
				base.PickerDialog.ErrorMessage = StringResourceManager.GetString("AudiencePickerFatalError");
			}
			base.PickerDialog.Results = dataTable;
			return total;
		}
	}

	/// <summary>Populates a <see cref="T:Microsoft.SharePoint.WebControls.PickerEntity" /> object with the audience information from the provided query results data row.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.WebControls.PickerEntity" /> object that contains the audience information.</returns>
	/// <param name="dr">The <see cref="T:System.Data.DataRow" /> object that represents a row of audience data from which the <see cref="T:Microsoft.SharePoint.WebControls.PickerEntity" /> object is populated.</param>
	public override PickerEntity GetEntity(DataRow dr)
	{
		if (dr == null)
		{
			return null;
		}
		PickerEntity pickerEntity = new PickerEntity();
		pickerEntity.IsResolved = true;
		pickerEntity.Key = (string)dr["ID"];
		pickerEntity.DisplayText = (string)dr["DisplayName"];
		pickerEntity.Description = (string)dr["Description"];
		pickerEntity.EntityData.Clear();
		pickerEntity.EntityData.Add("Type", (string)dr["Type"]);
		pickerEntity.EntityData.Add("Description", (string)dr["Description"]);
		pickerEntity.EntityData.Add("MailNickname", (string)dr["MailNickname"]);
		pickerEntity.EntityData.Add("TotalMembers", (string)dr["TotalMembers"]);
		return pickerEntity;
	}

	private DataTable CreateDataTable()
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		foreach (string columnName3 in ((TableResultControl)base.PickerDialog.ResultControl).ColumnNames)
		{
			DataColumn dataColumn = new DataColumn();
			dataColumn.DataType = typeof(string);
			dataColumn.ColumnName = columnName3;
			dataTable.Columns.Add(dataColumn);
		}
		string[] array = new string[2] { "Type", "ID" };
		string[] array2 = array;
		foreach (string columnName2 in array2)
		{
			DataColumn dataColumn = new DataColumn();
			dataColumn.DataType = typeof(string);
			dataColumn.ColumnName = columnName2;
			dataTable.Columns.Add(dataColumn);
		}
		return dataTable;
	}
}
