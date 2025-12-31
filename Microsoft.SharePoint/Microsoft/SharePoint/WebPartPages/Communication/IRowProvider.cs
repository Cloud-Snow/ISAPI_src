using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Enables a Web Part to send a row of data to a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IRowConsumer" />, <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer" />, <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer" />, or <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersInConsumer" /> interface.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartRow instead")]
public interface IRowProvider
{
	/// <summary>Sends the names and display names of the fields in the provided row.</summary>
	event RowProviderInitEventHandler RowProviderInit;

	/// <summary>Occurs when the selected row in a provider Web Part changes, such as when a row is updated or selected.</summary>
	event RowReadyEventHandler RowReady;
}
