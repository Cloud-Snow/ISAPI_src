using System;
using Microsoft.Office.Server.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class GroupProfileSubtypePropertyManager : ProfileSubtypePropertyManager
{
	internal GroupProfileSubtypePropertyManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, ProfileTypePropertyManager profileTypePropertyManager, int subTypeId)
		: base(userProfileApplicationProxy, partitionID, profileTypePropertyManager, subTypeId)
	{
	}

	protected override void LoadProperties()
	{
		foreach (int value in Enum.GetValues(typeof(Microsoft.Office.Server.UserProfiles.GroupPropertyId)))
		{
			ProfileTypeProperty typeProperty = new ProfileTypeProperty(m_UserProfileApplicationProxy, m_partitionID, new CoreProperty(m_UserProfileApplicationProxy, m_partitionID, (Microsoft.Office.Server.UserProfiles.GroupPropertyId)value));
			ProfileSubtypeProperty profileSubtypeProperty = new ProfileSubtypeProperty(m_UserProfileApplicationProxy, m_partitionID, typeProperty, value);
			m_PropertiesByName[profileSubtypeProperty.Name.Trim()] = profileSubtypeProperty;
			m_PropertiesByURI[profileSubtypeProperty.URI.Trim()] = profileSubtypeProperty;
			m_PropertiesByID[profileSubtypeProperty.PropertyID] = profileSubtypeProperty;
			base.Properties.Add(profileSubtypeProperty);
		}
	}
}
