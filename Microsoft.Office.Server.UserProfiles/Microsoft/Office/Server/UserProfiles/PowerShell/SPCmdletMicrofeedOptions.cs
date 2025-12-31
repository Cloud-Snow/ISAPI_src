using System;
using System.Globalization;
using System.Text;
using Microsoft.Office.Server.Administration;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

internal sealed class SPCmdletMicrofeedOptions
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	private Microsoft.Office.Server.Administration.UserProfileApplication m_userProfileApplication;

	private Guid m_partitionID;

	internal int m_MaxPostLength;

	internal int m_MaxMentions;

	internal int m_MaxTags;

	internal bool m_AsyncRefs;

	internal int m_CacheLookupMs;

	private Microsoft.Office.Server.Administration.UserProfileApplication UPA => m_userProfileApplication;

	public int MaxPostLength
	{
		get
		{
			return m_MaxPostLength;
		}
		set
		{
			m_MaxPostLength = value;
		}
	}

	public int MaxMentions
	{
		get
		{
			return m_MaxMentions;
		}
		set
		{
			m_MaxMentions = value;
		}
	}

	public int MaxTags
	{
		get
		{
			return m_MaxTags;
		}
		set
		{
			m_MaxTags = value;
		}
	}

	public bool AsyncRefs
	{
		get
		{
			return m_AsyncRefs;
		}
		set
		{
			m_AsyncRefs = value;
		}
	}

	public int MaxCacheMs
	{
		get
		{
			return m_CacheLookupMs;
		}
		set
		{
			m_CacheLookupMs = value;
		}
	}

	public SPCmdletMicrofeedOptions(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionId)
	{
		m_userProfileApplicationProxy = userProfileApplicationProxy;
		m_userProfileApplication = m_userProfileApplicationProxy.GetUserProfileApplication();
		m_partitionID = partitionId;
		TenantInit();
	}

	private void TenantInit()
	{
		if (m_partitionID != Guid.Empty && UPA != null)
		{
			m_MaxPostLength = UPA.FeedCacheMaxPostLength;
			m_MaxMentions = UPA.FeedCacheMaxPostMentions;
			m_MaxTags = UPA.FeedCacheMaxPostTags;
			m_AsyncRefs = UPA.FeedCacheRefPostsAsync;
			m_CacheLookupMs = UPA.FeedCacheLookupTimeoutMs;
		}
	}

	internal void Update(bool? userAsyncRefs, int userMaxPostLength, int userMaxMentions, int userMaxTags, int cacheMs, out StringBuilder result)
	{
		bool flag = false;
		result = new StringBuilder();
		if (UPA == null)
		{
			result.AppendLine(string.Format(CultureInfo.InvariantCulture, "UserProfileApplicationProxy.UserProfileApplication has null upa"));
			return;
		}
		if (cacheMs != 0 && MaxCacheMs != cacheMs)
		{
			result.AppendLine(string.Format(CultureInfo.InvariantCulture, "MaxCacheMs was {0} now {1}", new object[2] { MaxCacheMs, cacheMs }));
			MaxCacheMs = cacheMs;
			UPA.FeedCacheLookupTimeoutMs = MaxCacheMs;
			flag = true;
		}
		if (userAsyncRefs.HasValue && AsyncRefs != userAsyncRefs)
		{
			result.AppendLine(string.Format(CultureInfo.InvariantCulture, "AsyncRefs was {0} now {1}", new object[2] { AsyncRefs, userAsyncRefs }));
			AsyncRefs = userAsyncRefs.Value;
			UPA.FeedCacheRefPostsAsync = AsyncRefs;
			flag = true;
		}
		if (userMaxPostLength != 0 && MaxPostLength != userMaxPostLength)
		{
			result.AppendLine(string.Format(CultureInfo.InvariantCulture, "MaxPostLength was {0} now {1}", new object[2] { MaxPostLength, userMaxPostLength }));
			MaxPostLength = userMaxPostLength;
			UPA.FeedCacheMaxPostLength = MaxPostLength;
			flag = true;
		}
		if (userMaxMentions != 0 && MaxMentions != userMaxMentions)
		{
			result.AppendLine(string.Format(CultureInfo.InvariantCulture, "MaxMentions was {0} now {1}", new object[2] { MaxMentions, userMaxMentions }));
			MaxMentions = userMaxMentions;
			UPA.FeedCacheMaxPostMentions = MaxMentions;
			flag = true;
		}
		if (userMaxTags != 0 && MaxTags != userMaxTags)
		{
			result.AppendLine(string.Format(CultureInfo.InvariantCulture, "MaxTags was {0} now {1}", new object[2] { MaxTags, userMaxTags }));
			MaxTags = userMaxTags;
			UPA.FeedCacheMaxPostTags = MaxTags;
			flag = true;
		}
		if (flag)
		{
			UPA.Update();
		}
		else
		{
			result.AppendLine("Not updated");
		}
	}
}
