using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Defines events that a Web Part can implement so that it can provide an entire list (rowset) of data to another Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListConsumer" /> interface.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartTable instead")]
public interface IListProvider
{
	/// <summary>Occurs as the initialization event that provides a list of the field names of data and an optional list of field display names to a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListConsumer" /> interface.</summary>
	event ListProviderInitEventHandler ListProviderInit;

	/// <summary>Occurs when the entire list has been retrieved and is ready to be sent to a Web Part that implements the IListConsumer interface.</summary>
	event ListReadyEventHandler ListReady;

	/// <summary>Occurs only when the first batch or page of data is ready to be sent to a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListConsumer" /> interface.</summary>
	event PartialListReadyEventHandler PartialListReady;
}
