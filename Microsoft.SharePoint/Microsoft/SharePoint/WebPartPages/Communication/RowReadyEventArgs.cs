using System;
using System.Data;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Provides the current row value from a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider" /> interface when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider.RowReady" /> event occurs.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartRow instead")]
public class RowReadyEventArgs : EventArgs
{
	private DataRow[] rows;

	private string selectionStatus;

	/// <summary>Gets or sets the selected or updated rows to send when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider.RowReady" /> event occurs in a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider" /> interface.</summary>
	/// <returns>An array of strings containing the selected or updated rows.</returns>
	public DataRow[] Rows
	{
		get
		{
			return rows;
		}
		set
		{
			rows = value;
		}
	}

	/// <summary>Gets or sets the type of the row selected. </summary>
	/// <returns>The type of row currently selected. SelectionStatus can have one of the following three case-sensitive values.Value DescriptionNewIndicates that the new or star row is selected in a datasheet view control.NoneIndicates that no row is selected.StandardIndicates that a standard row is selected.</returns>
	public string SelectionStatus
	{
		get
		{
			return selectionStatus;
		}
		set
		{
			selectionStatus = value;
		}
	}

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.RowReadyEventArgs" /> class.</summary>
	public RowReadyEventArgs()
	{
	}
}
