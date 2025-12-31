using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Designer("Microsoft.SharePoint.Portal.WebControls.Designer.QueryResultsDesigner")]
[Guid("9f40ce06-e668-46d8-8739-efb4678e7c36")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:ListResultsBase")]
public abstract class ListResultsBase : DataResultBase
{
	internal const string m_strECB = "ECB";

	private int m_iStartRowIndex;

	private int m_iEndRowIndex;

	internal override bool SupportSearchSummary => false;

	internal override bool SupportQueryTime => false;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override bool SupportShowHideDetail => false;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override int RowNumberForEachItem => 1;

	internal override bool SupportRowSeparator => true;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ListResultsBase()
	{
		base.MaxMatchingItemsNumber = 50;
		base.SupportPaging = false;
		base.SupportActionsMenu = true;
		base.FixLayout = false;
		base.SpacingStyleSheetID = 70;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected override void OnInit(object sender, EventArgs e)
	{
		if (!base.OnlyShowUpUnderPortalSite || base.UnderPortalSite)
		{
			base.OnInit(sender, e);
			if (string.IsNullOrEmpty(base.DataColumnURISchema))
			{
				throw new ArgumentException("DataColumn Schema not specified in subclass.");
			}
			if (string.IsNullOrEmpty(base.ColumnURIs))
			{
				throw new ArgumentException("Column URIs not specified in subclass.");
			}
			base.ColumnNumberForEachItem = m_rgColumnURIs.Length;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="strQuery"></param>
	/// <param name="startRowIndex"></param>
	/// <param name="endRowIndex"></param>
	protected sealed override object IssueQuery(string strQuery, int startRowIndex, int endRowIndex)
	{
		m_iStartRowIndex = startRowIndex;
		m_iEndRowIndex = endRowIndex;
		return m_dataStorage;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="queryHandle"></param>
	protected sealed override object GetQueryResults(object queryHandle)
	{
		FillListData(m_iStartRowIndex, m_iEndRowIndex);
		return m_dataStorage;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="startRowIndex"></param>
	/// <param name="endRowIndex"></param>
	protected virtual void FillListData(int startRowIndex, int endRowIndex)
	{
	}

	internal override string GenerateMenuButtonHtmlForItem(object oneDataRow, int iRow, string strHtmlInECB)
	{
		if (!base.SupportActionsMenu)
		{
			return string.Empty;
		}
		HtmlMenuButton htmlMenuButton = null;
		if (IsResultTableContainsColumn("ECB"))
		{
			try
			{
				htmlMenuButton = (HtmlMenuButton)GetDataRowColumnValue(oneDataRow, "ECB");
			}
			catch (Exception)
			{
				return string.Empty;
			}
		}
		if (htmlMenuButton != null)
		{
			return htmlMenuButton.RenderAsHtml();
		}
		return string.Empty;
	}
}
