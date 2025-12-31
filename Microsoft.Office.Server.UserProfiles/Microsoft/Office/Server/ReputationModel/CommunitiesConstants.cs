using System;

namespace Microsoft.Office.Server.ReputationModel;

internal sealed class CommunitiesConstants
{
	public static readonly Guid Site_FeatureId = new Guid("961D6A9C-4388-4cf2-9733-38EE8C89AFD4");

	public static readonly Guid ContentReputation_BestResponseId_FieldId = new Guid("A8B93FBA-7396-443D-9884-EE332CAA4560");

	public static readonly Guid ContentReputation_LikesCount_FieldId = new Guid("6E4D832B-F610-41a8-B3E0-239608EFDA41");

	public static readonly Guid ContentReputation_LikedBy_FieldId = new Guid("2CDCD5EB-846D-4f4d-9AAF-73E8E73C7312");

	public static readonly Guid ContentReputation_LastRatedOrLikedBy_FieldId = new Guid("5D45DB58-9AE3-4541-9BD0-759872D0D8D6");

	private CommunitiesConstants()
	{
	}
}
