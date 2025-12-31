namespace Microsoft.Office.RecordsManagement.RecordsRepository;

public enum RecordDeclarationPermissions
{
	/// <summary />
	Invalid = 0,
	/// <summary />
	AllListContributors = 1,
	/// <summary />
	OnlyAdmins = 2,
	/// <summary />
	OnlyPolicy = int.MaxValue
}
