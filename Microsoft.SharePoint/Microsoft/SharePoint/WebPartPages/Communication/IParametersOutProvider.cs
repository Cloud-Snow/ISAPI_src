using System;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Allows a provider Web Part to communicate its parameter list to other Web Parts.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public interface IParametersOutProvider
{
	/// <summary>Allows the provider Web Part to pass initialization information about the parameters it is providing to the other connected parts.</summary>
	event ParametersOutProviderInitEventHandler ParametersOutProviderInit;

	/// <summary>Occurs when the parameter list is ready to be sent to the consumer Web Part from a provider Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IParametersOutProvider" /> interface. On the client computer, it can occur any time; however, it is typically raised when a parameter is updated or selected. On the server, it should be raised in the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPart.PartCommunicationMain" />method.</summary>
	event ParametersOutReadyEventHandler ParametersOutReady;

	/// <summary>Occurs when the provider Web Part has no parameter values to pass to the other connected parts.</summary>
	event NoParametersOutEventHandler NoParametersOut;
}
