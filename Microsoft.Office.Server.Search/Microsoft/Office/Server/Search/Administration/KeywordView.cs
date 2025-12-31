using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Defines the keyword views that are available for the <see cref="M:Microsoft.Office.Server.Search.Administration.Keywords.GetFilteredKeywords" /> method of the <see cref="T:Microsoft.Office.Server.Search.Administration.Keywords" /> class.</summary>
[DataContract]
public enum KeywordView
{
	/// <summary>Specifies to view all keywords.</summary>
	[EnumMember]
	AllKeywords,
	/// <summary>Specifies to view expired keywords.</summary>
	[EnumMember]
	ExpiredKeywords,
	/// <summary>Specifies to view keywords needing review.</summary>
	[EnumMember]
	ReviewKeywords
}
