using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "SetUserPhotoRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class SetUserPhotoRequest : Request
{
	private byte[] UserPhotoField;

	private string UserPrincipalNameField;

	[DataMember]
	internal byte[] UserPhoto
	{
		get
		{
			return UserPhotoField;
		}
		set
		{
			UserPhotoField = value;
		}
	}

	[DataMember]
	internal string UserPrincipalName
	{
		get
		{
			return UserPrincipalNameField;
		}
		set
		{
			UserPrincipalNameField = value;
		}
	}
}
