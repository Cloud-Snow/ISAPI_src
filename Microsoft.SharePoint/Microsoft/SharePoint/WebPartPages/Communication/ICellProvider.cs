using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Enables a Web Part to communicate with a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer" /> interface to work with a single value item.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartField instead")]
public interface ICellProvider
{
	/// <summary>Provides <see cref="P:Microsoft.SharePoint.WebPartPages.Communication.CellProviderInitEventArgs.FieldName" /> and <see cref="P:Microsoft.SharePoint.WebPartPages.Communication.CellProviderInitEventArgs.FieldDisplayName" /> property values to a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer" /> interface.</summary>
	event CellProviderInitEventHandler CellProviderInit;

	/// <summary>Occurs when a cell changes such as when a cell is selected or updated.</summary>
	event CellReadyEventHandler CellReady;

	/// <summary>An event handler for receiving initialization information passed by the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer.CellConsumerInit" /> event of a connected Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer" /> interface. The delegate for this event handler is <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.CellConsumerInitEventHandler" />.</summary>
	/// <param name="sender">A reference to the consumer Web Part.</param>
	/// <param name="cellConsumerInitEventArgs">The argument data structure passed by the consumer Web Part.</param>
	void CellConsumerInit(object sender, CellConsumerInitEventArgs cellConsumerInitEventArgs);
}
