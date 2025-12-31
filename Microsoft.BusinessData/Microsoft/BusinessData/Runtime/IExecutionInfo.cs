using System;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents the root interface for ExecutionInfo classes; contains contextual information.</summary>
public interface IExecutionInfo : IDisposable
{
	/// <summary>Represents the external system instance on which methods are to be executed.</summary>
	/// <returns>The external system instance.</returns>
	ILobSystemInstance LobSystemInstance { get; }

	/// <summary>Represents an exception thrown during execution.</summary>
	/// <returns>The thrown exception.</returns>
	Exception Exception { get; }
}
