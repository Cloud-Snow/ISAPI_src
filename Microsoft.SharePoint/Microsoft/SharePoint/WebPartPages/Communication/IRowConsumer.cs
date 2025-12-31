using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Enables a Web Part to communicate with a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider" /> interface (or that supports a suitable transformer) to work with a row of data.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartRow instead")]
public interface IRowConsumer
{
	/// <summary>Implements an event handler to receive initialization information when it is connected to Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider" /> interface.</summary>
	/// <param name="sender">A reference to the Web Part that is the source of the event.</param>
	/// <param name="rowProviderInitEventArgs">The RowProviderInit event data.</param>
	void RowProviderInit(object sender, RowProviderInitEventArgs rowProviderInitEventArgs);

	/// <summary>Provides an event handler for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider.RowReady" /> event of a provider Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider" />interface.</summary>
	/// <param name="sender">A reference to the Web Part that is the source of the event.</param>
	/// <param name="rowReadyEventArgs">The RowReady event data.</param>
	void RowReady(object sender, RowReadyEventArgs rowReadyEventArgs);
}
