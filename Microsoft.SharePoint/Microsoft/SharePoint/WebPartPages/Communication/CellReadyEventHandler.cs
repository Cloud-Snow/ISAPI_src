using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Represents the method that will handle the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.ICellProvider.CellReady" /> event fired by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellProvider" /> interface.</summary>
/// <param name="sender">The source of the event, the Web Part.</param>
/// <param name="e">A CellReadyEventArgs that contains the event data.</param>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartField instead")]
public delegate void CellReadyEventHandler(object sender, CellReadyEventArgs e);
