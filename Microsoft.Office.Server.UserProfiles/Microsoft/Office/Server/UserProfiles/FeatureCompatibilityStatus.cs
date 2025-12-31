using System;

namespace Microsoft.Office.Server.UserProfiles;

internal class FeatureCompatibilityStatus
{
	public bool IsConfident;

	public DateTime Expiration;

	public bool FeatureActivationStatus;

	public int CompatibilityLevel;

	private FeatureCompatibilityStatus()
	{
	}

	public static Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus GetDefaultWithTTL(TimeSpan timeToLive)
	{
		Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus featureCompatibilityStatus = new Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus();
		featureCompatibilityStatus.FeatureActivationStatus = false;
		featureCompatibilityStatus.CompatibilityLevel = -1;
		featureCompatibilityStatus.Expiration = DateTime.UtcNow.Add(timeToLive);
		featureCompatibilityStatus.IsConfident = false;
		return featureCompatibilityStatus;
	}

	public static Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus CreateForResultWithTTL(bool featureActivated, int compatibilityLevel, TimeSpan timeToLive)
	{
		Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus featureCompatibilityStatus = new Microsoft.Office.Server.UserProfiles.FeatureCompatibilityStatus();
		featureCompatibilityStatus.FeatureActivationStatus = featureActivated;
		featureCompatibilityStatus.CompatibilityLevel = compatibilityLevel;
		featureCompatibilityStatus.Expiration = DateTime.UtcNow.Add(timeToLive);
		featureCompatibilityStatus.IsConfident = true;
		return featureCompatibilityStatus;
	}
}
