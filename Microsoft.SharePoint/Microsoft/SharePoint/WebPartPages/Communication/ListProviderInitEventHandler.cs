using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Represents the method that will handle the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IListProvider.ListProviderInit" /> event fired by a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPart" /> class that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListProvider" />interface.</summary>
/// <param name="sender">The source of the event, the WebPart.</param>
/// <param name="e">A <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ListProviderInitEventArgs" />that contains the event data.</param>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartTable instead")]
public delegate void ListProviderInitEventHandler(object sender, ListProviderInitEventArgs e);
