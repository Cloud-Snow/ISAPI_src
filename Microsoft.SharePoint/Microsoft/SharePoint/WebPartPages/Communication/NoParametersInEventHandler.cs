using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <param name="sender"></param>
/// <param name="e"></param>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public delegate void NoParametersInEventHandler(object sender, EventArgs e);
