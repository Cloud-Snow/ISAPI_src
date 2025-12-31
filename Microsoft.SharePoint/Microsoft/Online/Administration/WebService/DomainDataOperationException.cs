using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "DomainDataOperationException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(DefaultDomainDeletionException))]
[KnownType(typeof(DefaultDomainInvalidAuthenticationException))]
[KnownType(typeof(DefaultDomainUnsetException))]
[KnownType(typeof(DomainCapabilitySetException))]
[KnownType(typeof(DomainCapabilityUnavailableException))]
[KnownType(typeof(DomainCapabilityUnsetException))]
[KnownType(typeof(DomainHasChildDomainException))]
[KnownType(typeof(DomainLiveNamespaceAuthenticationException))]
[KnownType(typeof(DomainLiveNamespaceExistsException))]
[KnownType(typeof(DomainLiveNamespaceUnmanagedException))]
[KnownType(typeof(DomainLiveNamespaceUriConflictException))]
[KnownType(typeof(DomainNameForbiddenWordException))]
[KnownType(typeof(DomainNotEmptyException))]
[KnownType(typeof(DomainNotRootException))]
[KnownType(typeof(DomainOverlappingOperationException))]
[KnownType(typeof(DomainPendingDeletionException))]
[KnownType(typeof(DomainUnexpectedAuthenticationException))]
[KnownType(typeof(DomainVerificationMissingCnameException))]
[KnownType(typeof(DomainVerificationMissingDnsRecordException))]
[KnownType(typeof(DomainVerificationWrongCnameTargetException))]
[KnownType(typeof(InitialDomainDeletionException))]
[KnownType(typeof(InitialDomainUpdateException))]
[KnownType(typeof(SetUnverifiedDomainAsDefaultException))]
internal class DomainDataOperationException : DataOperationException
{
	private string DomainNameField;

	[DataMember]
	internal string DomainName
	{
		get
		{
			return DomainNameField;
		}
		set
		{
			DomainNameField = value;
		}
	}
}
