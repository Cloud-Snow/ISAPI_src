using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "RequiredPropertyNotSetException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RequiredPropertyNotSetException : MsolAdministrationException
{
	private string ParentObjectTypeField;

	private string PropertyNameField;

	[DataMember]
	internal string ParentObjectType
	{
		get
		{
			return ParentObjectTypeField;
		}
		set
		{
			ParentObjectTypeField = value;
		}
	}

	[DataMember]
	internal string PropertyName
	{
		get
		{
			return PropertyNameField;
		}
		set
		{
			PropertyNameField = value;
		}
	}
}
