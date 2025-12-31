using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the filter types that are available for the <see cref="M:Microsoft.Office.Server.Search.Administration.Keywords.GetFilteredKeywords" /> method of the <see cref="T:Microsoft.Office.Server.Search.Administration.Keywords" /> class.</summary>
[DataContract]
public enum KeywordFilter
{
	/// <summary>Specifies the keyword filter for the keyword.</summary>
	[EnumMember]
	Keyword,
	/// <summary>Specifies the keyword filter for the keyword's synonyms.</summary>
	[EnumMember]
	Synonyms,
	/// <summary>Specifies the keyword filter for the best bet title.</summary>
	[EnumMember]
	BestBetTitle,
	/// <summary>Specifies the keyword filter for the best bet URL.</summary>
	[EnumMember]
	BestBetUrl,
	/// <summary>Specifies the keyword filter for the best bet contact name.</summary>
	[EnumMember]
	Contact,
	/// <summary>No filter is specified.</summary>
	[EnumMember]
	None
}
