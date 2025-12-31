using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "StringLengthValidationException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class StringLengthValidationException : PropertyValidationException
{
	private int? MaxLengthField;

	private int? MinLengthField;

	[DataMember]
	internal int? MaxLength
	{
		get
		{
			return MaxLengthField;
		}
		set
		{
			MaxLengthField = value;
		}
	}

	[DataMember]
	internal int? MinLength
	{
		get
		{
			return MinLengthField;
		}
		set
		{
			MinLengthField = value;
		}
	}
}
