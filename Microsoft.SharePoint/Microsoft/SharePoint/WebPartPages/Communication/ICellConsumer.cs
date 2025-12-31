using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartField instead")]
public interface ICellConsumer
{
	/// <summary>An initialization event. This event handler is of type CellConsumerInitEventHandler.</summary>
	event CellConsumerInitEventHandler CellConsumerInit;

	/// <summary>Handles the initialization event <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.ICellProvider.CellProviderInit" />. This event handler is of type CellProviderInitEventHandler.</summary>
	/// <param name="sender">Reference to the consumer Web Part.</param>
	/// <param name="cellProviderInitArgs">The arguments passed by the provider Web Part.</param>
	void CellProviderInit(object sender, CellProviderInitEventArgs cellProviderInitArgs);

	/// <summary>Called after the CellReady event for a connected Web Part occurs, such as when a cell is selected or updated. This event handler is of type <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.CellReadyEventHandler" />.</summary>
	/// <param name="sender">The Web Part that is the source of the event.</param>
	/// <param name="cellReadyArgs">The event data.</param>
	void CellReady(object sender, CellReadyEventArgs cellReadyArgs);
}
