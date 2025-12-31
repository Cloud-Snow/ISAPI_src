using System;
using System.IO;

namespace Microsoft.BusinessData.SystemSpecific;

/// <summary>Represents an interface that is implemented by all shims that need to support information streaming.</summary>
public interface IStreamingAdapterObject : IDisposable
{
	/// <summary>Gets the information stream.</summary>
	/// <returns>The stream.</returns>
	Stream GetStream();
}
