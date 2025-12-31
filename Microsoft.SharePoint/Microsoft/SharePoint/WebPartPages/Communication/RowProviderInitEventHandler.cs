using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Represents the method that handles the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider.RowProviderInit" />event fired by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider" /> interface.</summary>
/// <param name="sender">The source of the event, the Web Part.</param>
/// <param name="e">A<see cref="T:Microsoft.SharePoint.WebPartPages.Communication.RowProviderInitEventArgs" />that contains the event data.</param>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartRow instead")]
public delegate void RowProviderInitEventHandler(object sender, RowProviderInitEventArgs e);
