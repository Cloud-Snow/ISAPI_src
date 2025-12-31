using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Represents the method that will handle the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer.CellConsumerInit" /> event fired by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer" /> interface.</summary>
/// <param name="sender">The source of the event, the WebPart.</param>
/// <param name="e">A<see cref="T:Microsoft.SharePoint.WebPartPages.Communication.CellProviderInitEventArgs" />that contains the event data.</param>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartField instead")]
public delegate void CellConsumerInitEventHandler(object sender, CellConsumerInitEventArgs e);
