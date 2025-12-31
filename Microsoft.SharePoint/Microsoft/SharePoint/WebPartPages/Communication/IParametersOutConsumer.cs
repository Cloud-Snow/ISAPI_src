using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface to communicate its parameter list to a consumer Web Part implementing this interface. These interfaces also allow passing through other information such as a selected row.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public interface IParametersOutConsumer
{
	/// <summary>Provides an event handler for a consumer Web Part to process the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider.ParametersOutProviderInit" /> event of a provider Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface.</summary>
	/// <param name="sender">A Web Part that implements the IParametersOutProvider interface.</param>
	/// <param name="parametersOutProviderInitEventArgs">A ParametersOutProviderInitEventArgs that provides an array of <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ParameterOutProperty" /> objects. Each object contains property values for a parameter.</param>
	void ParametersOutProviderInit(object sender, ParametersOutProviderInitEventArgs parametersOutProviderInitEventArgs);

	/// <summary>Provides an event handler for the consumer Web Part to process the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider.ParametersOutReady" /> event of a provider Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface.</summary>
	/// <param name="sender">A Web Part that implements the IParametersOutProvider interface.</param>
	/// <param name="parametersOutReadyEventArgs">A ParametersOutReadyEventArgs that provides an array of string parameter values through its ParameterValues property. The number and order of parameters contained in this array must match those specified by the ParametersOutProviderInitEventArgs argument of the ParametersOutProviderInit method.</param>
	void ParametersOutReady(object sender, ParametersOutReadyEventArgs parametersOutReadyEventArgs);

	/// <summary>Provides an event handler for a consumer Web Part to process the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider.NoParametersOut" /> event of a provider Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface.</summary>
	/// <param name="sender">A Web Part that implements the IParametersOutProvider interface.</param>
	/// <param name="e">A System.EventArgs object.</param>
	void NoParametersOut(object sender, EventArgs e);
}
