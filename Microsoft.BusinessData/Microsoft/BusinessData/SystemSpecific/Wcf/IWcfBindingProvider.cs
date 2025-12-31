using System.ServiceModel.Channels;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.SystemSpecific.Wcf;

/// <summary>Represents an interface that is required to implement a user-generated proxy.</summary>
public interface IWcfBindingProvider
{
	/// <summary>Creates and returns a binding that is combined with a supplied implementation ClientBase and Endpoint address URI to generate a proxy.</summary>
	/// <returns>A binding combined with a supplied implementation ClientBase and Endpoint address URI. 
	/// </returns>
	/// <param name="lobSystemInstance">The external system instance object.</param>
	/// <param name="existingBinding">The existing binding or can be null.</param>
	Binding CreateBinding(ILobSystemInstance lobSystemInstance, Binding existingBinding);
}
