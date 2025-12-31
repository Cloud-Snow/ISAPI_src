using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.ReputationModel;

internal sealed class RatingsFeatureConstants
{
	public const string RatingsExperience_Name = "Ratings_VotingExperience";

	public const string RatingsExperience_Likes_Value = "Likes";

	public const string RatingsExperience_Ratings_Value = "Ratings";

	public static readonly Guid RatingsFieldGuid_FeatureId = new Guid("915c240e-a6cc-49b8-8b2c-0bff8b553ed3");

	public static readonly Guid RatingsFieldGuid_AverageRating = new Guid("5a14d1ab-1513-48c7-97b3-657a5ba6c742");

	public static readonly Guid RatingsFieldGuid_RatingCount = new Guid("b1996002-9167-45e5-a4df-b2c41c6723c7");

	public static readonly Guid RatingsFieldGuid_RatedBy = new Guid("4D64B067-08C3-43DC-A87B-8B8E01673313");

	public static readonly Guid RatingsFieldGuid_Ratings = new Guid("434F51FB-FFD2-4A0E-A03B-CA3131AC67BA");

	public static readonly char ratingValuesDelimiter = ',';

	public static List<Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<Guid, string>> reputationAllFields = new List<Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<Guid, string>>
	{
		new Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<Guid, string>(RatingsFieldGuid_AverageRating, "Ratings"),
		new Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<Guid, string>(RatingsFieldGuid_RatingCount, "Ratings"),
		new Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<Guid, string>(RatingsFieldGuid_RatedBy, "Ratings"),
		new Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<Guid, string>(RatingsFieldGuid_Ratings, "Ratings"),
		new Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<Guid, string>(Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId, "Likes"),
		new Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<Guid, string>(Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikedBy_FieldId, "Likes")
	};

	private RatingsFeatureConstants()
	{
	}
}
