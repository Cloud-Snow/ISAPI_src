using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "GetHeaderInfoResponse", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class GetHeaderInfoResponse : Response
{
	private Context ContextHeaderField;

	private string ContextHeaderNameField;

	private ContractVersionHeader ContractVersionHeaderField;

	private string ContractVersionHeaderNameField;

	private string DiagnosticDataHeaderNameField;

	private string DiagnosticHeaderNameField;

	private string HeaderNameSpaceField;

	private string IdentityHeaderNameField;

	private UserIdentityHeader ReturnValueField;

	private ServerHeader ServerHeaderField;

	private string ServerHeaderNameField;

	private TrackingHeader TrackingHeaderField;

	private string TrackingHeaderNameField;

	[DataMember]
	internal Context ContextHeader
	{
		get
		{
			return ContextHeaderField;
		}
		set
		{
			ContextHeaderField = value;
		}
	}

	[DataMember]
	internal string ContextHeaderName
	{
		get
		{
			return ContextHeaderNameField;
		}
		set
		{
			ContextHeaderNameField = value;
		}
	}

	[DataMember]
	internal ContractVersionHeader ContractVersionHeader
	{
		get
		{
			return ContractVersionHeaderField;
		}
		set
		{
			ContractVersionHeaderField = value;
		}
	}

	[DataMember]
	internal string ContractVersionHeaderName
	{
		get
		{
			return ContractVersionHeaderNameField;
		}
		set
		{
			ContractVersionHeaderNameField = value;
		}
	}

	[DataMember]
	internal string DiagnosticDataHeaderName
	{
		get
		{
			return DiagnosticDataHeaderNameField;
		}
		set
		{
			DiagnosticDataHeaderNameField = value;
		}
	}

	[DataMember]
	internal string DiagnosticHeaderName
	{
		get
		{
			return DiagnosticHeaderNameField;
		}
		set
		{
			DiagnosticHeaderNameField = value;
		}
	}

	[DataMember]
	internal string HeaderNameSpace
	{
		get
		{
			return HeaderNameSpaceField;
		}
		set
		{
			HeaderNameSpaceField = value;
		}
	}

	[DataMember]
	internal string IdentityHeaderName
	{
		get
		{
			return IdentityHeaderNameField;
		}
		set
		{
			IdentityHeaderNameField = value;
		}
	}

	[DataMember]
	internal UserIdentityHeader ReturnValue
	{
		get
		{
			return ReturnValueField;
		}
		set
		{
			ReturnValueField = value;
		}
	}

	[DataMember]
	internal ServerHeader ServerHeader
	{
		get
		{
			return ServerHeaderField;
		}
		set
		{
			ServerHeaderField = value;
		}
	}

	[DataMember]
	internal string ServerHeaderName
	{
		get
		{
			return ServerHeaderNameField;
		}
		set
		{
			ServerHeaderNameField = value;
		}
	}

	[DataMember]
	internal TrackingHeader TrackingHeader
	{
		get
		{
			return TrackingHeaderField;
		}
		set
		{
			TrackingHeaderField = value;
		}
	}

	[DataMember]
	internal string TrackingHeaderName
	{
		get
		{
			return TrackingHeaderNameField;
		}
		set
		{
			TrackingHeaderNameField = value;
		}
	}
}
