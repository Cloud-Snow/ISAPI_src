using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "AddUserWithRoleRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class AddUserWithRoleRequest : Request
{
	private AccountSkuIdentifier[] LicenseAssignmentField;

	private LicenseOption[] LicenseOptionsField;

	private string PasswordField;

	private Guid RoleObjectIdField;

	private User UserField;

	[DataMember]
	internal AccountSkuIdentifier[] LicenseAssignment
	{
		get
		{
			return LicenseAssignmentField;
		}
		set
		{
			LicenseAssignmentField = value;
		}
	}

	[DataMember]
	internal LicenseOption[] LicenseOptions
	{
		get
		{
			return LicenseOptionsField;
		}
		set
		{
			LicenseOptionsField = value;
		}
	}

	[DataMember]
	internal string Password
	{
		get
		{
			return PasswordField;
		}
		set
		{
			PasswordField = value;
		}
	}

	[DataMember]
	internal Guid RoleObjectId
	{
		get
		{
			return RoleObjectIdField;
		}
		set
		{
			RoleObjectIdField = value;
		}
	}

	[DataMember]
	internal User User
	{
		get
		{
			return UserField;
		}
		set
		{
			UserField = value;
		}
	}
}
