using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Allows a consumer Web Part to communicate its parameter list to other Web Parts.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public interface IParametersInConsumer
{
	/// <summary>Allows the consumer Web Part to pass initialization information about the parameters it is expecting to the other connected parts.</summary>
	event ParametersInConsumerInitEventHandler ParametersInConsumerInit;

	/// <summary>Provides an event handler for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersInProvider.ParametersInReady" /> event of a provider Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersInProvider" /> interface.</summary>
	/// <param name="sender">A Web Part that implements the IParametersInProvider interface.</param>
	/// <param name="parametersInReadyEventArgs">A ParametersInReadyEventArgs that provides an array of string parameter values through its ParameterValues property. The number and order of parameters contained in this array must match those specified by the ParametersInConsumerInitEventArgs argument of the ParametersInConsumerInit method.</param>
	void ParametersInReady(object sender, ParametersInReadyEventArgs parametersInReadyEventArgs);

	/// <summary>Provides an event handler for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersInProvider.NoParametersIn" /> event of a provider Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersInProvider" /> interface.</summary>
	/// <param name="sender">A Web Part that implements the IParametersInProvider interface.</param>
	/// <param name="e">A System.EventArgs object.</param>
	void NoParametersIn(object sender, EventArgs e);
}
