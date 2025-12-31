using System;
using System.Collections.Generic;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

internal sealed class PersonalSiteDeploymentFeaturesUtility
{
	private static Dictionary<string, PersonalSiteCapabilities> SiteScopedCapabilityMap = new Dictionary<string, PersonalSiteCapabilities>
	{
		{
			"B2741073-A92B-4836-B1D8-D5E9D73679BB",
			PersonalSiteCapabilities.Social
		},
		{
			"0EE1129F-A2F3-41A9-9E9C-C7EE619A8C33",
			PersonalSiteCapabilities.Storage
		},
		{
			"08585E12-4762-4CC9-842A-A8D7B074BDB7",
			PersonalSiteCapabilities.Education
		}
	};

	private static Dictionary<string, PersonalSiteCapabilities> WebScopedCapabilityMap = new Dictionary<string, PersonalSiteCapabilities> { 
	{
		"89D1184C-8191-4303-A430-7A24291531C9",
		PersonalSiteCapabilities.MyTasksDashboard
	} };

	internal static PersonalSiteCapabilities GetEffectiveCapabilitiesFromSiteFeatures(SPSite personalSite)
	{
		PersonalSiteCapabilities personalSiteCapabilities = PersonalSiteCapabilities.None;
		SPWeb rootWeb = personalSite.RootWeb;
		foreach (KeyValuePair<string, PersonalSiteCapabilities> item in SiteScopedCapabilityMap)
		{
			Guid featureId = new Guid(item.Key);
			if (personalSite.Features[featureId] != null)
			{
				personalSiteCapabilities |= item.Value;
			}
		}
		foreach (KeyValuePair<string, PersonalSiteCapabilities> item2 in WebScopedCapabilityMap)
		{
			Guid featureId2 = new Guid(item2.Key);
			if (rootWeb.Features[featureId2] != null)
			{
				personalSiteCapabilities |= item2.Value;
			}
		}
		return personalSiteCapabilities;
	}
}
