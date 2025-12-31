using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Server.Directory;

namespace Microsoft.Office.Server.UserProfiles;

internal static class SharedSPDirectoryInternals
{
	public static volatile AdapterManager CurrentAdapterManager;

	public static readonly Dictionary<string, long> SharePointProviderPropertyNameToUpaPropertyIdMap = new Dictionary<string, long>
	{
		{
			User.BuiltInSchema.Properties.AboutMe,
			16L
		},
		{
			User.BuiltInSchema.Properties.Assistant,
			21L
		},
		{
			User.BuiltInSchema.Resources.MySite,
			22L
		},
		{
			User.BuiltInSchema.Properties.Birthday,
			5010L
		},
		{
			User.BuiltInSchema.Properties.HireDate,
			5014L
		},
		{
			User.BuiltInSchema.Properties.Responsibility,
			5005L
		},
		{
			User.BuiltInSchema.Properties.Skills,
			5006L
		},
		{
			User.BuiltInSchema.Properties.Interests,
			5007L
		},
		{
			User.BuiltInSchema.Properties.PastProjects,
			5015L
		},
		{
			User.BuiltInSchema.Properties.Schools,
			5016L
		},
		{
			User.BuiltInSchema.Properties.PrincipalName,
			5090L
		},
		{
			User.BuiltInSchema.Properties.Tags,
			5095L
		},
		{
			User.BuiltInSchema.Resources.PointPublishingPersonalSiteUrl,
			7001L
		},
		{
			User.BuiltInSchema.Properties.TenantInstanceId,
			7002L
		}
	};

	public static readonly Dictionary<long, string> UpaPropertyIdToSharePointProviderPropertyNameMap = SharePointProviderPropertyNameToUpaPropertyIdMap.ToDictionary((KeyValuePair<string, long> pair) => pair.Value, (KeyValuePair<string, long> pair) => pair.Key);
}
