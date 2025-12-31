using System;
using System.Data;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Provides the list of data to the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IListProvider.ListReady" />event of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListProvider" />interface.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartTable instead")]
public class ListReadyEventArgs : EventArgs
{
	private DataTable list;

	/// <summary>Gets or sets the list provided by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListProvider" /> interface when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IListProvider.ListReady" />event occurs.</summary>
	/// <returns>A System.Data.DataTable that contains the provided list of data.</returns>
	public DataTable List
	{
		get
		{
			return list;
		}
		set
		{
			list = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ListReadyEventArgs" /> class.</summary>
	public ListReadyEventArgs()
	{
	}
}
