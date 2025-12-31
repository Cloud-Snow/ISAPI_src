using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "LicenseErrorDetail", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class LicenseErrorDetail : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string[] DependsOnServicePlansField;

	private LicenseErrorType ErrorTypeField;

	private bool IsWarningField;

	private string[] ServicePlansField;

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
	internal string[] DependsOnServicePlans
	{
		get
		{
			return DependsOnServicePlansField;
		}
		set
		{
			DependsOnServicePlansField = value;
		}
	}

	[DataMember]
	internal LicenseErrorType ErrorType
	{
		get
		{
			return ErrorTypeField;
		}
		set
		{
			ErrorTypeField = value;
		}
	}

	[DataMember]
	internal bool IsWarning
	{
		get
		{
			return IsWarningField;
		}
		set
		{
			IsWarningField = value;
		}
	}

	[DataMember]
	internal string[] ServicePlans
	{
		get
		{
			return ServicePlansField;
		}
		set
		{
			ServicePlansField = value;
		}
	}
}
