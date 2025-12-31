using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ItemCountValidationException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(TooManySearchResultsException))]
[KnownType(typeof(TooManyUnverifiedDomainException))]
[KnownType(typeof(TooManyUserViewsException))]
internal class ItemCountValidationException : PropertyValidationException
{
	private int? MaxCountField;

	private int? MinCountField;

	[DataMember]
	internal int? MaxCount
	{
		get
		{
			return MaxCountField;
		}
		set
		{
			MaxCountField = value;
		}
	}

	[DataMember]
	internal int? MinCount
	{
		get
		{
			return MinCountField;
		}
		set
		{
			MinCountField = value;
		}
	}
}
