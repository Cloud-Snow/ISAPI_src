using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.SystemSpecific;

/// <summary>Represents an interface that enables retrieval of the Business Data Connectivity (BDC) service.</summary>
public interface IContextProperty
{
	/// <summary>Gets or sets the MethodInstance object for the calling method.</summary>
	/// <returns>The MethodInstance object.</returns>
	IMethodInstance MethodInstance { get; set; }

	/// <summary>Gets or sets the external system instance object for the calling method.</summary>
	/// <returns>The external system instance object.</returns>
	ILobSystemInstance LobSystemInstance { get; set; }

	/// <summary>Gets or sets the execution context set by the caller.</summary>
	/// <returns>The execution context set by the caller.</returns>
	IExecutionContext ExecutionContext { get; set; }
}
