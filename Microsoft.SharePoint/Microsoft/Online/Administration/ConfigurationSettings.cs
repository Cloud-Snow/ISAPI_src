using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "ConfigurationSettings", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ConfigurationSettings : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private Guid DefaultUserViewIdField;

	private int MaxCustomUserViewCountField;

	private int MaxUnverifiedDomainCountField;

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
	internal Guid DefaultUserViewId
	{
		get
		{
			return DefaultUserViewIdField;
		}
		set
		{
			DefaultUserViewIdField = value;
		}
	}

	[DataMember]
	internal int MaxCustomUserViewCount
	{
		get
		{
			return MaxCustomUserViewCountField;
		}
		set
		{
			MaxCustomUserViewCountField = value;
		}
	}

	[DataMember]
	internal int MaxUnverifiedDomainCount
	{
		get
		{
			return MaxUnverifiedDomainCountField;
		}
		set
		{
			MaxUnverifiedDomainCountField = value;
		}
	}
}
