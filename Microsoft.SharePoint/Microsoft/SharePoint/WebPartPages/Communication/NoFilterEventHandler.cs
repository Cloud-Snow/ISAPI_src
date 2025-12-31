using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Represents the method that will handle the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider.NoFilter" />event fired by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider" /> interface. Upon receiving a NoFilter event, a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer" /> interface should reuse the existing filter for the list.</summary>
/// <param name="sender">The source of the event, the Web Part.</param>
/// <param name="e">An EventArgs object that contains the event data.</param>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public delegate void NoFilterEventHandler(object sender, EventArgs e);
