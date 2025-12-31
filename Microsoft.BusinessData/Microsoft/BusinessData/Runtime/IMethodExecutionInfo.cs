using System;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Defines properties to handle method execution.</summary>
public interface IMethodExecutionInfo : IExecutionInfo, IDisposable
{
	/// <summary>Gets the parameter array.</summary>
	/// <returns>The parameter array.</returns>
	object[] Parameters { get; }

	/// <summary>Gets the method instance.</summary>
	/// <returns>The method instance.</returns>
	IMethodInstance MethodInstance { get; }

	/// <summary>Gets the system utility type.</summary>
	/// <returns>The system utility type.</returns>
	Type SystemUtilityType { get; }

	/// <summary>Gets the collection of filters.</summary>
	/// <returns>The collection of filters.</returns>
	IFilterCollection Filters { get; }
}
