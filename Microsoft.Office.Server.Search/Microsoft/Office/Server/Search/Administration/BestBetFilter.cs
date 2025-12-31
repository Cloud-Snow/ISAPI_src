using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the filter types available for the <see cref="M:Microsoft.Office.Server.Search.Administration.Keywords.GetFilteredBestBets" /> method of the <see cref="T:Microsoft.Office.Server.Search.Administration.Keywords" /> class.</summary>
[DataContract]
public enum BestBetFilter
{
	/// <summary>Specifies filter for the best bet title.</summary>
	[EnumMember]
	BestBetTitle,
	/// <summary>Specifies filter for the best bet URL.</summary>
	[EnumMember]
	BestBetUrl,
	/// <summary>Specifies filter for both the best bet title and URL.</summary>
	[EnumMember]
	Both,
	/// <summary>No filter specified.</summary>
	[EnumMember]
	None
}
