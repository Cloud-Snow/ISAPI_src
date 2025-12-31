using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.Office.Server.Microfeed;

internal class SPS2SSocialAppExecutionContext : Microsoft.Office.Server.UserProfiles.SPS2SAppExecutionContextBase
{
	internal enum ForceExecutionContext
	{
		Default,
		Local,
		Remote
	}

	private Microsoft.Office.Server.Microfeed.SPMicrofeedStoreContextWrapper m_storeWrapper;

	private Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier m_storeIdentifier;

	private ForceExecutionContext m_forceExecutionContext;

	public SPS2SSocialAppExecutionContext(Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier, ForceExecutionContext forceExecutionContext = ForceExecutionContext.Default)
	{
		m_storeIdentifier = storeIdentifier;
		m_storeWrapper = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.GetWrapper();
		m_forceExecutionContext = forceExecutionContext;
	}

	public static Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext FromEntity(MicroBlogEntity mbEntity)
	{
		bool flag = MicroBlogEntity.IsNullOrPlaceholder(mbEntity) || mbEntity.IsTag(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No) || mbEntity.IsDocument(Microsoft.Office.Server.Microfeed.ThrowExceptionOnFail.No);
		if (mbEntity.EntityType == MicroBlogEntityType.User && !MicroBlogEntity.HasPersistedPubfeed(mbEntity))
		{
			flag = true;
		}
		ForceExecutionContext forceExecutionContext = ForceExecutionContext.Default;
		if (flag || mbEntity.PersonalURI == null)
		{
			forceExecutionContext = ForceExecutionContext.Local;
		}
		else if (mbEntity.EntityType == MicroBlogEntityType.Site && mbEntity.Status == SPMicrofeedStatusCode.ServerErrorSiteNotFound)
		{
			forceExecutionContext = ForceExecutionContext.Remote;
		}
		Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(mbEntity);
		Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext sPS2SSocialAppExecutionContext = new Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext(storeIdentifier, forceExecutionContext);
		sPS2SSocialAppExecutionContext.DoNotAutoElevate = mbEntity.EntityType == MicroBlogEntityType.Site;
		return sPS2SSocialAppExecutionContext;
	}

	public static Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext FromPostIdentifier(Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier postIdentifier)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier storeIdentifier = new Microsoft.Office.Server.Microfeed.SPMicrofeedStoreIdentifier(postIdentifier);
		return new Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext(storeIdentifier);
	}

	public static Microsoft.Office.Server.Microfeed.SPS2SSocialAppExecutionContext FromPostIdentifier(string postIdentifier, MicroBlogEntity currentUser)
	{
		Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier postIdentifier2 = Microsoft.Office.Server.Microfeed.SPMicrofeedPostIdentifier.FromString(postIdentifier, currentUser);
		return FromPostIdentifier(postIdentifier2);
	}

	public override void EnsureInitialized()
	{
		if (!m_initialized)
		{
			if (m_forceExecutionContext != ForceExecutionContext.Default)
			{
				m_isLocal = m_forceExecutionContext == ForceExecutionContext.Local;
			}
			else
			{
				m_isLocal = Microsoft.Office.Server.Microfeed.SPMicrofeedStore.IsTargetLocal(m_storeIdentifier, m_doNotAutoElevate);
			}
			m_url = m_storeIdentifier.AuthorityUri;
			m_initialized = true;
		}
	}

	public override void Dispose()
	{
		base.Dispose();
		m_storeWrapper.Dispose();
	}
}
