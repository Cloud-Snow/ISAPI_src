using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Exceptions;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal class AdminExceptionWCF
{
	[DataMember]
	public string[] Values;

	[DataMember]
	public string ErrorCode { get; private set; }

	public AdminExceptionWCF(string Code, params string[] values)
	{
		ErrorCode = Code;
		Values = values;
	}
}
