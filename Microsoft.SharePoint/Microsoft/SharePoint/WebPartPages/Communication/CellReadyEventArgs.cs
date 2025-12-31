using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Provides the current cell value from a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellProvider" /> interface when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.ICellProvider.CellReady" /> event occurs.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartField instead")]
public class CellReadyEventArgs : EventArgs
{
	private object cell;

	/// <summary>Gets or sets the cell's data when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.ICellProvider.CellReady" /> event of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellProvider" /> interface occurs.</summary>
	/// <returns>The cell data.</returns>
	public object Cell
	{
		get
		{
			return cell;
		}
		set
		{
			cell = value;
		}
	}

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.CellReadyEventArgs" /> class.</summary>
	public CellReadyEventArgs()
	{
	}
}
