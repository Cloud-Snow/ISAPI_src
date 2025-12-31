using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Defines methods that a Web Part can implement so that it can consume an entire list (rowset) of data from another Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListProvider" /> interface.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartTable instead")]
public interface IListConsumer
{
	/// <summary>Provides an event handler for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IListProvider.ListProviderInit" /> event of a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListProvider" /> interface.</summary>
	/// <param name="sender">Reference to the consumer Web Part.</param>
	/// <param name="listProviderInitEventArgs">The arguments passed by the provider Web Part.</param>
	void ListProviderInit(object sender, ListProviderInitEventArgs listProviderInitEventArgs);

	/// <summary>Provides an event handler for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IListProvider.ListReady" /> event of a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListProvider" /> interface.</summary>
	/// <param name="sender">A Web Part that implements the IListProvider interface.</param>
	/// <param name="listReadyEventArgs">A ListReadyEventArgs that provides the list contents.</param>
	void ListReady(object sender, ListReadyEventArgs listReadyEventArgs);

	/// <summary>Provides an event handler for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IListProvider.PartialListReady" /> event of a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListProvider" /> interface.</summary>
	/// <param name="sender">A Web Part that implements the IListProvider interface.</param>
	/// <param name="partialListReadyEventArgs">A PartialListReadyEventArgs that provides the consumed list.</param>
	void PartialListReady(object sender, PartialListReadyEventArgs partialListReadyEventArgs);
}
