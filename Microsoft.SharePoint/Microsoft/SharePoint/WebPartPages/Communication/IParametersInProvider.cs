using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Allows a provider Web Part to communicate its parameter list to other consumer Web Parts.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public interface IParametersInProvider
{
	/// <summary>Occurs when the parameter list is ready to be sent to the consumer Web Part. On the client computer, it can occur at any time; however, it is typically raised when a parameter is updated or selected. On the server, it must be raised in the PartCommunicationMain method.</summary>
	event ParametersInReadyEventHandler ParametersInReady;

	/// <summary>Occurs when there is no parameter list available to be sent to the consumer Web Part.</summary>
	event NoParametersInEventHandler NoParametersIn;

	/// <summary>Provides an event handler for a provider Web Part to process the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IParametersInConsumer.ParametersInConsumerInit" /> event of a consumer Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersInConsumer" /> interface.</summary>
	/// <param name="sender">A Web Part that implements the IParametersInConsumer interface.</param>
	/// <param name="parametersInConsumerInitEventArgs">A ParametersInConsumerInitEventArgs that provides an array of <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ParameterInProperty" /> objects. Each item in the array contains property values for a parameter.</param>
	void ParametersInConsumerInit(object sender, ParametersInConsumerInitEventArgs parametersInConsumerInitEventArgs);
}
