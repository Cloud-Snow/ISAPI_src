using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ObjectNotFoundException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(CompanyNotFoundException))]
[KnownType(typeof(ContactNotFoundException))]
[KnownType(typeof(ContractNotFoundException))]
[KnownType(typeof(DomainNotFoundException))]
[KnownType(typeof(GroupMemberNotFoundException))]
[KnownType(typeof(GroupNotFoundException))]
[KnownType(typeof(InvalidContextException))]
[KnownType(typeof(PartnerNotFoundException))]
[KnownType(typeof(RoleMemberNotFoundException))]
[KnownType(typeof(RoleNotFoundException))]
[KnownType(typeof(ServicePrincipalNotFoundException))]
[KnownType(typeof(SubscriptionNotFoundException))]
[KnownType(typeof(UserNotFoundException))]
[KnownType(typeof(UserViewNotFoundException))]
internal class ObjectNotFoundException : DataOperationException
{
	private string ObjectKeyField;

	[DataMember]
	internal string ObjectKey
	{
		get
		{
			return ObjectKeyField;
		}
		set
		{
			ObjectKeyField = value;
		}
	}
}
