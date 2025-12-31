namespace Microsoft.SharePoint.Taxonomy.OM.CodeBehind;

public enum TreeNodeType
{
	/// <summary>Reserved for internal use.</summary>
	Root = 0,
	/// <summary>Reserved for internal use.</summary>
	Group = 1,
	/// <summary>Reserved for internal use.</summary>
	GroupNoDelete = 2,
	/// <summary>Reserved for internal use.</summary>
	TermSet = 3,
	/// <summary>Reserved for internal use.</summary>
	Term = 4,
	/// <summary>Reserved for internal use.</summary>
	KeywordSet = 6,
	/// <summary>Reserved for internal use.</summary>
	Keyword = 7,
	/// <summary>Reserved for internal use.</summary>
	SystemGroup = 8,
	/// <summary>Reserved for internal use.</summary>
	OrphanSet = 9,
	/// <summary>Reserved for internal use.</summary>
	Orphan = 10,
	/// <summary>Reserved for internal use.</summary>
	Ssp = 11,
	CustomDictionarySet = 12,
	/// <summary>Reserved for internal use.</summary>
	MinRange = -1,
	/// <summary>Reserved for internal use.</summary>
	MaxRange = 13
}
