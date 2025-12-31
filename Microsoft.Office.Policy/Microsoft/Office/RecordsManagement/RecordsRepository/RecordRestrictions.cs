using System;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

[Flags]
public enum RecordRestrictions
{
	/// <summary />
	None = 0,
	/// <summary />
	BlockDelete = 1,
	/// <summary />
	BlockEdit = 2
}
