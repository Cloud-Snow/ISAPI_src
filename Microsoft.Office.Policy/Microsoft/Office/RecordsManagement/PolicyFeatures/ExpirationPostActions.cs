using System;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

[Flags]
public enum ExpirationPostActions
{
	/// <summary />
	None = 0,
	/// <summary />
	Update = 1,
	/// <summary />
	Audit = 2,
	/// <summary />
	RefreshItem = 4,
	/// <summary />
	OnlyRecalc = 0x10,
	/// <summary />
	OnlyExempt = 0x20,
	/// <summary />
	RecalcExpirationDate = 0x11,
	/// <summary />
	ExemptFromPolicy = 0x21,
	/// <summary />
	Delete = 0x40,
	/// <summary />
	Recycle = 0x80,
	/// <summary />
	UndoCheckOutBeforeUpdate = 0x100,
	/// <summary />
	KeepCheckedOutToSystem = 0x1000,
	SkipSite = 0x10000,
	/// <summary />
	Default = 0x13
}
