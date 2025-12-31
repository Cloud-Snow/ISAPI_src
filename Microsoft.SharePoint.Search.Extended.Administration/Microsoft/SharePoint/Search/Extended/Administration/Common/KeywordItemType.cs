using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

[DataContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal enum KeywordItemType : byte
{
	[EnumMember]
	Synonym = 1,
	[EnumMember]
	Promotion,
	[EnumMember]
	BestBet,
	[EnumMember]
	FeaturedContent,
	[EnumMember]
	SearchSettingGroup,
	[EnumMember]
	Keyword,
	[EnumMember]
	Context,
	[EnumMember]
	PromotedDocument,
	[EnumMember]
	PromotedLocation,
	[EnumMember]
	PromotedExpression,
	[EnumMember]
	SearchSetting
}
