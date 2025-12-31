using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "GroupSearchDefinition", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class GroupSearchDefinition : SearchDefinition
{
	private GroupType? GroupTypeField;

	private bool? HasErrorsOnlyField;

	private string[] IncludedPropertiesField;

	private bool? IsAgentRoleField;

	private Guid? UserObjectIdField;

	private string UserPrincipalNameField;

	[DataMember]
	internal GroupType? GroupType
	{
		get
		{
			return GroupTypeField;
		}
		set
		{
			GroupTypeField = value;
		}
	}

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

	[DataMember]
	internal bool? IsAgentRole
	{
		get
		{
			return IsAgentRoleField;
		}
		set
		{
			IsAgentRoleField = value;
		}
	}

	[DataMember]
	internal Guid? UserObjectId
	{
		get
		{
			return UserObjectIdField;
		}
		set
		{
			UserObjectIdField = value;
		}
	}

	[DataMember]
	internal string UserPrincipalName
	{
		get
		{
			return UserPrincipalNameField;
		}
		set
		{
			UserPrincipalNameField = value;
		}
	}
}
