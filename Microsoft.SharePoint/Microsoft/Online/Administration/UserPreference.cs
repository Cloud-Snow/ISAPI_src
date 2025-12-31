using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "UserPreference", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class UserPreference : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string LanguageField;

	private string MobilePhoneField;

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
	internal string Language
	{
		get
		{
			return LanguageField;
		}
		set
		{
			LanguageField = value;
		}
	}

	[DataMember]
	internal string MobilePhone
	{
		get
		{
			return MobilePhoneField;
		}
		set
		{
			MobilePhoneField = value;
		}
	}
}
