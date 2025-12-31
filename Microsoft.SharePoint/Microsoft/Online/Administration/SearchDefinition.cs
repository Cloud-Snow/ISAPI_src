using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "SearchDefinition", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(ContactSearchDefinition))]
[KnownType(typeof(GroupMemberSearchDefinition))]
[KnownType(typeof(GroupSearchDefinition))]
[KnownType(typeof(PartnerContractSearchDefinition))]
[KnownType(typeof(ReferenceSearchDefinition))]
[KnownType(typeof(RoleMemberSearchDefinition))]
[KnownType(typeof(ServicePrincipalSearchDefinition))]
[KnownType(typeof(UserSearchDefinition))]
internal class SearchDefinition : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private int PageSizeField;

	private string SearchStringField;

	private SortDirection SortDirectionField;

	private SortField SortFieldField;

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
	internal int PageSize
	{
		get
		{
			return PageSizeField;
		}
		set
		{
			PageSizeField = value;
		}
	}

	[DataMember]
	internal string SearchString
	{
		get
		{
			return SearchStringField;
		}
		set
		{
			SearchStringField = value;
		}
	}

	[DataMember]
	internal SortDirection SortDirection
	{
		get
		{
			return SortDirectionField;
		}
		set
		{
			SortDirectionField = value;
		}
	}

	[DataMember]
	internal SortField SortField
	{
		get
		{
			return SortFieldField;
		}
		set
		{
			SortFieldField = value;
		}
	}
}
