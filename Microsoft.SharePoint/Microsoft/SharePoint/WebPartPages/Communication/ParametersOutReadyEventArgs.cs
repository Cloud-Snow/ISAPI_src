using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Provides an array of parameter values to the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider.ParametersOutReady" /> event of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public class ParametersOutReadyEventArgs : EventArgs
{
	private string[] paramValues;

	/// <summary>Gets or sets the parameter values provided by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider.ParametersOutReady" /> event occurs</summary>
	/// <returns>An array of parameter values.</returns>
	public string[] ParameterValues
	{
		get
		{
			return paramValues;
		}
		set
		{
			paramValues = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ParametersOutReadyEventArgs" /> class.</summary>
	public ParametersOutReadyEventArgs()
	{
	}
}
