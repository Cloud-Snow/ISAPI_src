using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.Office.Server.Microfeed;

internal class SPMicrofeedStoreContextWrapper : Microsoft.Office.Server.UserProfiles.ScopedRequestSingleton
{
	protected const string SingletonKeyName = "SPMicrofeedStoreContextWrapper";

	private Microsoft.Office.Server.Microfeed.SPMicrofeedStore m_store;

	internal Microsoft.Office.Server.Microfeed.SPMicrofeedStore Store
	{
		get
		{
			return m_store;
		}
		set
		{
			m_store = value;
		}
	}

	public SPMicrofeedStoreContextWrapper()
		: base("SPMicrofeedStoreContextWrapper", "Singleton")
	{
		if (m_isRoot)
		{
			m_store = new Microsoft.Office.Server.Microfeed.SPMicrofeedStore(isTrusted: true);
		}
		else
		{
			m_store = GetSingleton<Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper>().Store;
		}
	}

	protected override void Dispose(bool isDisposing)
	{
		if (m_isRoot)
		{
			m_store.Dispose();
		}
		base.Dispose(isDisposing);
	}
}
