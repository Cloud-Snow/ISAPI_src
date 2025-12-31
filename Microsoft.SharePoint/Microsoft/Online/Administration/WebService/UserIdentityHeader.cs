using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "UserIdentityHeader", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class UserIdentityHeader : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string LiveTokenField;

	private string UserPrincipalNameField;

	private string UserPuidField;

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataField;
		}
		set
		{
			extensionDataField = value;
		}
	}

	[DataMember]
	internal string LiveToken
	{
		get
		{
			return LiveTokenField;
		}
		set
		{
			LiveTokenField = value;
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

	[DataMember]
	internal string UserPuid
	{
		get
		{
			return UserPuidField;
		}
		set
		{
			UserPuidField = value;
		}
	}
}
