using System;

namespace Microsoft.Office.Server.Search.Administration.TopologyExport;

[Flags]
public enum TopologySettingsXmlOptions
{
	/// <summary />
	None = 0,
	/// <summary />
	WriteComponentIds = 1,
	WriteForTopolgyUI = 2
}
