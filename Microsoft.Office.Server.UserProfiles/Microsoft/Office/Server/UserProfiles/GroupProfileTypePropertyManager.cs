using System;
using Microsoft.Office.Server.Administration;

namespace Microsoft.Office.Server.UserProfiles;

internal class GroupProfileTypePropertyManager : ProfileTypePropertyManager
{
	internal GroupProfileTypePropertyManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionId, CorePropertyManager manager)
		: base(userProfileApplicationProxy, partitionId, manager, ProfileType.Group)
	{
	}

	protected override void LoadProperties()
	{
		foreach (int value in Enum.GetValues(typeof(Microsoft.Office.Server.UserProfiles.GroupPropertyId)))
		{
			CoreProperty coreProperty = new CoreProperty(m_UserProfileApplicationProxy, m_partitionID, (Microsoft.Office.Server.UserProfiles.GroupPropertyId)value);
			ProfileTypeProperty profileTypeProperty = new ProfileTypeProperty(m_UserProfileApplicationProxy, m_partitionID, coreProperty);
			m_PropertiesByName[profileTypeProperty.Name.Trim()] = profileTypeProperty;
			m_PropertiesByURI[profileTypeProperty.URI.Trim()] = profileTypeProperty;
			m_PropertiesByID[profileTypeProperty.PropertyID] = profileTypeProperty;
			base.Properties.Add(profileTypeProperty);
		}
	}
}
