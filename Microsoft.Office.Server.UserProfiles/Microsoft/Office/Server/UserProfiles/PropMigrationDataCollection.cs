using System.Collections;
using System.Collections.Generic;

namespace Microsoft.Office.Server.UserProfiles;

internal class PropMigrationDataCollection : IEnumerable
{
	private List<Microsoft.Office.Server.UserProfiles.PropMigrationData> m_props;

	private int m_SchemaVersion;

	internal int SchemaVersion => m_SchemaVersion;

	internal Microsoft.Office.Server.UserProfiles.PropMigrationData this[int n] => m_props[n];

	private PropMigrationDataCollection(List<Microsoft.Office.Server.UserProfiles.PropMigrationData> props, int nSchemaVersion)
	{
		m_props = props;
		m_SchemaVersion = nSchemaVersion;
	}

	internal static Microsoft.Office.Server.UserProfiles.PropMigrationDataCollection CreatePropMigrationData(UserProfileManager mgr)
	{
		PropertyDataTypeCollection propertyDataTypes = mgr.PropertyDataTypes;
		List<Microsoft.Office.Server.UserProfiles.PropMigrationData> list = new List<Microsoft.Office.Server.UserProfiles.PropMigrationData>();
		ProfileSubtypePropertyManager defaultProfileSubtypeProperties = mgr.DefaultProfileSubtypeProperties;
		foreach (ProfileSubtypeProperty item in defaultProfileSubtypeProperties)
		{
			Microsoft.Office.Server.UserProfiles.PropMigrationData propMigrationData = Microsoft.Office.Server.UserProfiles.PropMigrationData.CreateSinglePropMigrationData(propertyDataTypes, new Property(item));
			if (propMigrationData != null)
			{
				list.Add(propMigrationData);
			}
		}
		return new Microsoft.Office.Server.UserProfiles.PropMigrationDataCollection(list, defaultProfileSubtypeProperties.ReplicableSchemaVersion);
	}

	public IEnumerator GetEnumerator()
	{
		return m_props.GetEnumerator();
	}
}
