using System;
using System.IO;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a field of an instance that has stream data.</summary>
public interface IStreamableField : IDisposable
{
	/// <summary>Gets the instance that this field belongs to.</summary>
	/// <returns>The instance this field belongs to.</returns>
	IInstance ParentInstance { get; }

	/// <summary>Gets the name of the MethodInstance that implements the access to the corresponding streamable field.</summary>
	/// <returns>The name of the MethodInstance.</returns>
	string StreamAccessorName { get; }

	/// <summary>Returns the data stream of the field.</summary>
	/// <returns>The data stream.</returns>
	Stream GetData();
}
