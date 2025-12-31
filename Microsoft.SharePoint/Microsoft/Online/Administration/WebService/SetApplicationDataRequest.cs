using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;
using System.Xml;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "SetApplicationDataRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class SetApplicationDataRequest : Request
{
	private string ApplicationKeyField;

	private XmlElement ApplicationValueField;

	[DataMember]
	internal string ApplicationKey
	{
		get
		{
			return ApplicationKeyField;
		}
		set
		{
			ApplicationKeyField = value;
		}
	}

	[DataMember]
	internal XmlElement ApplicationValue
	{
		get
		{
			return ApplicationValueField;
		}
		set
		{
			ApplicationValueField = value;
		}
	}
}
