using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Represents the method that will handle the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer.FilterConsumerInit" /> event fired by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer" /> interface.</summary>
/// <param name="sender">The source of the event, the Web Part.</param>
/// <param name="e">A FilterConsumerInitEventArgs that contains the event data.</param>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public delegate void FilterConsumerInitEventHandler(object sender, FilterConsumerInitEventArgs e);
