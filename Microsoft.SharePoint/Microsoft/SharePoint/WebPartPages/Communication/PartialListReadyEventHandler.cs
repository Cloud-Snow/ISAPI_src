using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Represents the method that will handle the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IListProvider.PartialListReady" /> event of a <see cref="T:Microsoft.SharePoint.WebPartPages.WebPart" /> class that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListProvider" />interface.</summary>
/// <param name="sender">The source of the event, the WebPart.</param>
/// <param name="e">A <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.PartialListReadyEventArgs" /> that contains the event data.</param>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartTable instead")]
public delegate void PartialListReadyEventHandler(object sender, PartialListReadyEventArgs e);
