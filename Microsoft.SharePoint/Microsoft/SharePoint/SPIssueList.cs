using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents an issues list.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPIssueList : SPList
{
	/// <summary>Specifies the kind of report to use in displaying data from an Issues list.</summary>
	public enum ReportType
	{
		/// <summary>Specifies a report by category.</summary>
		ByCategory,
		/// <summary>Specifies a report by owner.</summary>
		ByOwner,
		/// <summary>Specifies a report that shows the number of issues that were created over a date range.</summary>
		CreationTimeline,
		/// <summary>Specifies a report that shows the number of issues over a date range.</summary>
		StatusTimeline
	}

	/// <summary>Obsolete. Use the <see cref="P:Microsoft.SharePoint.SPList.EnableAssignToEmail" /> property of the <see cref="T:Microsoft.SharePoint.SPList" /> class to specify whether e-mail notification is enabled. (In Windows SharePoint Services 2.0, the EnableAssignedToEmail property got or set a Boolean value that specified whether to send an e-mail alert when an item in the issues list was assigned to a user and the item changed.) </summary>
	/// <returns>true to enable assigned-to e-mail; otherwise, false.</returns>
	public bool EnableAssignedToEmail
	{
		get
		{
			return (base.Flags & 0x40) != 0;
		}
		set
		{
			if (value)
			{
				base.Flags |= 64uL;
				m_ListAttributesDict["EnableAssignToEmail"] = 1;
			}
			else
			{
				base.Flags &= 4294967231uL;
				m_ListAttributesDict["EnableAssignToEmail"] = 0;
			}
		}
	}

	internal SPIssueList(SPListCollection lists, object[,] arrListProps, uint iRow)
		: base(lists, arrListProps, iRow)
	{
	}

	/// <summary>Obsolete. Creates a report for an Issues list. </summary>
	/// <returns>true if the report is successfully created; otherwise, false.</returns>
	/// <param name="Category">A string that specifies a category for the issue. Set to null to return all categories in the report.</param>
	/// <param name="Status">A string that specifies the status for the issue. Set to null to create a report that includes all statuses for an issue.</param>
	/// <param name="AssignedToUserId">An unsigned 32-bit integer that specifies the ID of the user to whom the issue is assigned. Set to -1 to create a report on issues assigned to all users.</param>
	/// <param name="CreatedByUserId">An unsigned 32-bit integer that specifies the ID of the user who created the issue. Set to -1 to create a report on issues created by all users.</param>
	/// <param name="StartDate">A string that specifies the start date for the issue according to the Coordinated Universal Time (UTC) in the format yyyymmddThhmmssZ.</param>
	/// <param name="EndDate">A string that specifies the end date for the issue according to the Coordinated Universal Time (UTC) in the format yyyymmddThhmmssZ.</param>
	/// <param name="type">A <see cref="T:Microsoft.SharePoint.SPIssueList.ReportType" /> value that specifies the kind of report to return. The following table shows which of the other parameters to specify for this method based on the type of report that is specified.TypeParametersByCategory<paramref name="Category, Status" />ByOwner<paramref name="AssignedToUserID, Status" />CreationTimeline<paramref name="Category, CreatedByUserID, StartDate, EndDate" />StatusTimeline<paramref name="Category, AssignedToUserID, StartDate, EndDate, Status" /></param>
	/// <param name="rowsCount">An unsigned 32-bit integer that returns the number of rows that are used in the report.</param>
	/// <param name="colsCount">An unsigned 32-bit integer that returns the number of columns that are used in the report.</param>
	/// <param name="reportdata">An object that returns the data in the report.</param>
	public bool CreateIssueReport(string Category, string Status, uint AssignedToUserId, uint CreatedByUserId, string StartDate, string EndDate, ReportType type, out uint rowsCount, out uint colsCount, out object reportdata)
	{
		return CreateIssueReport(Category, Status, AssignedToUserId, CreatedByUserId, StartDate, EndDate, type, bUseIntlDate: true, out rowsCount, out colsCount, out reportdata);
	}

	/// <summary>Creates a report for an Issues list.   </summary>
	/// <returns>Obsolete. Always returns true.</returns>
	/// <param name="Category">A string that specifies a category for the issue. Set to null to return all categories in the report.</param>
	/// <param name="Status">A string that specifies the status for the issue. Set to null to create a report that includes all statuses for an issue.  </param>
	/// <param name="AssignedToUserId">An unsigned 32-bit integer that specifies the ID of the user to whom the issue is assigned. Set to -1 to create a report on issues assigned to all users.  </param>
	/// <param name="CreatedByUserId">An unsigned 32-bit integer that specifies the ID of the user who created the issue. Set to -1 to create a report on issues created by all users. </param>
	/// <param name="StartDate">A string that specifies the start date for the issue according to the Coordinated Universal Time (UTC) in the format yyyymmddThhmmssZ.  </param>
	/// <param name="EndDate">A string that specifies the end date for the issue according to the Coordinated Universal Time (UTC) in the format yyyymmddThhmmssZ.  </param>
	/// <param name="type">A <see cref="T:Microsoft.SharePoint.SPIssueList.ReportType" /> value that specifies the kind of report to return. The following table shows which of the other parameters to specify for this method based on the type of report that is specified.TypeParametersByCategory<paramref name="Category, Status" />ByOwner<paramref name="AssignedToUserID, Status" />CreationTimeline<paramref name="Category, CreatedByUserID, StartDate, EndDate" />StatusTimeline<paramref name="Category, AssignedToUserID, StartDate, EndDate, Status" /></param>
	/// <param name="bUseIntlDate"></param>
	/// <param name="rowsCount">An unsigned 32-bit integer that returns the number of rows that are used in the report. </param>
	/// <param name="colsCount">An unsigned 32-bit integer that returns the number of columns that are used in the report.  </param>
	/// <param name="reportdata">An object that returns the data in the report.  </param>
	[Obsolete("CreateIssueReport is no longer supported; It always returns true, 0 rowsCount, 0 colsCount, null reportdata.", false)]
	public bool CreateIssueReport(string Category, string Status, uint AssignedToUserId, uint CreatedByUserId, string StartDate, string EndDate, ReportType type, bool bUseIntlDate, out uint rowsCount, out uint colsCount, out object reportdata)
	{
		rowsCount = 0u;
		colsCount = 0u;
		reportdata = null;
		return true;
	}

	/// <param name="w"></param>
	protected internal override void SetAttributesForPropertiesXML(XmlTextWriter w)
	{
		base.SetAttributesForPropertiesXML(w);
		w.WriteAttributeString("EnableAssignedToEmail", EnableAssignedToEmail.ToString());
	}
}
