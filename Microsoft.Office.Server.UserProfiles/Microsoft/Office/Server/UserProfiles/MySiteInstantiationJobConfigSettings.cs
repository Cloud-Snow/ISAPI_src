using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("38BD380F-9923-48A4-8BB7-35AB8EE1FE23")]
internal class MySiteInstantiationJobConfigSettings : SPPersistedObject
{
	private static string s_MySiteInstantiationJobConfigSettingsName = "MySiteInstantiationJobConfigSettings";

	private static Guid s_MySiteInstantiationJobConfigSettingsGuid = new Guid("34998127-0598-4E59-85CE-32CD74C70622");

	[Persisted]
	private int m_numberOfInstantiationQueues;

	public static Guid MySiteInstantiationJobConfigSettingsGuid => s_MySiteInstantiationJobConfigSettingsGuid;

	public static string MySiteInstantiationJobConfigSettingsName => s_MySiteInstantiationJobConfigSettingsName;

	public int NumberOfInstantiationQueues
	{
		get
		{
			return m_numberOfInstantiationQueues;
		}
		set
		{
			if (value < 0 || value > 5)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_numberOfInstantiationQueues = value;
			ULS.SendTraceTag(2488461u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "MySiteInstantiationJobConfigSettings::NumberOfInstantiationQueues set to {0}.", m_numberOfInstantiationQueues);
		}
	}

	public override string DisplayName => StringResourceManager.GetString("MySite_InstantiationQueue_Interactive_JobConfigSettings");

	public MySiteInstantiationJobConfigSettings()
	{
	}

	public MySiteInstantiationJobConfigSettings(SPWebApplication parent, Guid id)
		: base(MySiteInstantiationJobConfigSettingsName, parent, id)
	{
	}
}
