using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents the state of the <see cref="T:Microsoft.BusinessData.Infrastructure.AccessDeniedException" /> object.</summary>
[DataContract]
public sealed class AccessDeniedExceptionState : BdcExceptionState
{
	[DataMember]
	internal string CurrentIdentity;

	[DataMember]
	internal string SecurableObjectTypeName;

	[DataMember]
	internal string SecurableObjectName;

	/// <summary>Reconstructs the exception object.</summary>
	/// <returns>The Business Data Catalog exception object.</returns>
	public override BdcException ReconstructException => new AccessDeniedException(this);

	/// <summary>Constructs a new instance of the class.</summary>
	public AccessDeniedExceptionState()
	{
	}
}
