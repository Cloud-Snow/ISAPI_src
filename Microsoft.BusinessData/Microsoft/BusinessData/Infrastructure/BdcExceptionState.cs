using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents the Business Data Catalog exception state that users can access for marshalling their implementations.</summary>
[DataContract]
[KnownType(typeof(AccessDeniedExceptionState))]
public class BdcExceptionState
{
	[DataMember]
	internal string Message;

	[DataMember]
	internal string ServerStackTrace;

	[DataMember]
	internal string InnerExceptionTypeFullName;

	[DataMember]
	internal string InnerExceptionToStringed;

	/// <summary>Contains the stack trace of the server when the exception happens on the server and is caught on the client.</summary>
	/// <returns>The stack trace of the server.</returns>
	public virtual BdcException ReconstructException => new BdcException(this);

	/// <summary>Constructs a new instance of the class.</summary>
	public BdcExceptionState()
	{
	}
}
