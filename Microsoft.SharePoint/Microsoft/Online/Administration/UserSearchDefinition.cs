using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "UserSearchDefinition", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class UserSearchDefinition : SearchDefinition
{
	private AccountSkuIdentifier AccountSkuField;

	private bool? BlackberryUsersOnlyField;

	private string CityField;

	private string CountryField;

	private string DepartmentField;

	private string DomainNameField;

	private UserEnabledFilter? EnabledFilterField;

	private bool? HasErrorsOnlyField;

	private string[] IncludedPropertiesField;

	private bool? LicenseReconciliationNeededOnlyField;

	private bool? ReturnDeletedUsersField;

	private string StateField;

	private bool? SynchronizedField;

	private string TitleField;

	private bool? UnlicensedUsersOnlyField;

	private string UsageLocationField;

	[DataMember]
	internal AccountSkuIdentifier AccountSku
	{
		get
		{
			return AccountSkuField;
		}
		set
		{
			AccountSkuField = value;
		}
	}

	[DataMember]
	internal bool? BlackberryUsersOnly
	{
		get
		{
			return BlackberryUsersOnlyField;
		}
		set
		{
			BlackberryUsersOnlyField = value;
		}
	}

	[DataMember]
	internal string City
	{
		get
		{
			return CityField;
		}
		set
		{
			CityField = value;
		}
	}

	[DataMember]
	internal string Country
	{
		get
		{
			return CountryField;
		}
		set
		{
			CountryField = value;
		}
	}

	[DataMember]
	internal string Department
	{
		get
		{
			return DepartmentField;
		}
		set
		{
			DepartmentField = value;
		}
	}

	[DataMember]
	internal string DomainName
	{
		get
		{
			return DomainNameField;
		}
		set
		{
			DomainNameField = value;
		}
	}

	[DataMember]
	internal UserEnabledFilter? EnabledFilter
	{
		get
		{
			return EnabledFilterField;
		}
		set
		{
			EnabledFilterField = value;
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
	internal bool? LicenseReconciliationNeededOnly
	{
		get
		{
			return LicenseReconciliationNeededOnlyField;
		}
		set
		{
			LicenseReconciliationNeededOnlyField = value;
		}
	}

	[DataMember]
	internal bool? ReturnDeletedUsers
	{
		get
		{
			return ReturnDeletedUsersField;
		}
		set
		{
			ReturnDeletedUsersField = value;
		}
	}

	[DataMember]
	internal string State
	{
		get
		{
			return StateField;
		}
		set
		{
			StateField = value;
		}
	}

	[DataMember]
	internal bool? Synchronized
	{
		get
		{
			return SynchronizedField;
		}
		set
		{
			SynchronizedField = value;
		}
	}

	[DataMember]
	internal string Title
	{
		get
		{
			return TitleField;
		}
		set
		{
			TitleField = value;
		}
	}

	[DataMember]
	internal bool? UnlicensedUsersOnly
	{
		get
		{
			return UnlicensedUsersOnlyField;
		}
		set
		{
			UnlicensedUsersOnlyField = value;
		}
	}

	[DataMember]
	internal string UsageLocation
	{
		get
		{
			return UsageLocationField;
		}
		set
		{
			UsageLocationField = value;
		}
	}
}
