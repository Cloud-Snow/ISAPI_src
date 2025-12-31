namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Indicates the patterns Microsoft Office SharePoint Server 2007 can use while for searching vocabulary items in choice lists.</summary>
public enum ChoiceListSearchOption
{
	/// <summary>When you use the ExactMatch option, Microsoft Office SharePoint Server 2007 searches for the following pattern: search = search;</summary>
	ExactMatch,
	/// <summary>When you use the Contains option, Microsoft Office SharePoint Server 2007 searches for the following pattern: search = "%" + search + "%";</summary>
	Contains,
	/// <summary>When you use the StartsWith option, Microsoft Office SharePoint Server 2007 searches for the following pattern: search = search + "%";</summary>
	StartsWith
}
