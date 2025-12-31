using System;

namespace Microsoft.Office.Server.Search.Query;

[Flags]
public enum ResubmitFlag
{
	/// <summary />
	NoResubmit = 1,
	/// <summary />
	EnableSpellcheckOnResubmit = 0x1F30,
	/// <summary />
	EnableSpellcheckSuggestOnResubmit = 0x2000,
	/// <summary />
	EnableStemmingOnResubmit = 0x40,
	/// <summary />
	AddSynonymsAutomatically = 0x8000000
}
