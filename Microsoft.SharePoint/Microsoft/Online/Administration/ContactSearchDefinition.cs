using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "ContactSearchDefinition", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ContactSearchDefinition : SearchDefinition
{
	private bool? HasErrorsOnlyField;

	private string[] IncludedPropertiesField;

	[DataMember]
	internal bool? HasErrorsOnly
	{
		get
		{
			return HasErrorsOnlyField;
		}
		set
		{
			HasErrorsOnlyField = value;
		}
	}

	[DataMember]
	internal string[] IncludedProperties
	{
		get
		{
			return IncludedPropertiesField;
		}
		set
		{
			IncludedPropertiesField = value;
		}
	}
}
