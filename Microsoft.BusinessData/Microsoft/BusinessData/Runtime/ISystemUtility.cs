using System.Collections;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents the primary interface implemented by custom shims.</summary>
public interface ISystemUtility
{
	/// <summary>Gets the TypeReflector instance that should be used with this SystemUtility by default. </summary>
	/// <returns>The TypeReflector instance.</returns>
	ITypeReflector DefaultTypeReflector { get; }

	/// <summary>Gets the ConnectionManager instance that should be used with this system utility by default. This property should return null if the Shim is not capable of explicit connection management.
	/// </summary>
	/// <returns>The ConnectionManager instance</returns>
	IConnectionManager DefaultConnectionManager { get; }

	/// <summary>Executes a MethodInstance in the model against the given LobSystem instance with given parameters.</summary>
	/// <param name="mi">MethodInstance that is being executed.</param>
	/// <param name="si">LobSystemInstance which the method instance is being executed against.</param>
	/// <param name="args">Parameters of the method. The size of the parameter array is equal to the number of parameter objects in the method, and the values are going to be passed in order. Out and return parameters will be null.</param>
	/// <param name="context">ExecutionContext where this execution is happening in. This value will be null if ExecutionContext is not created.</param>
	void ExecuteStatic(IMethodInstance mi, ILobSystemInstance si, object[] args, IExecutionContext context);

	/// <summary>Converts line-of-business data stream into an enumerator of raw AdapterObjects.</summary>
	/// <returns>An enumerator.</returns>
	/// <param name="rawStream">Line-of-business data stream to convert.</param>
	/// <param name="sharedEntityState">Shared state of EntityInstance that are going to be generated from the returned enumeration.</param>
	IEnumerator CreateEntityInstanceDataEnumerator(object rawStream, ISharedEntityState sharedEntityState);
}
