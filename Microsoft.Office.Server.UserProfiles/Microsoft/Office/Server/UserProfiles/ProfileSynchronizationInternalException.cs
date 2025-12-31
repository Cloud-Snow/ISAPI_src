using System;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileSynchronizationInternalException : Exception
{
	private int m_sqlErrorCode;

	private bool m_suppressWatson;

	internal int SQLErrorCode
	{
		get
		{
			return m_sqlErrorCode;
		}
		set
		{
			m_sqlErrorCode = value;
		}
	}

	internal bool SuppressWatson => m_suppressWatson;

	internal ProfileSynchronizationInternalException(string strMessage)
		: this(strMessage, 0)
	{
	}

	internal ProfileSynchronizationInternalException(string strMessage, Exception innerException)
		: base(strMessage, innerException)
	{
	}

	internal ProfileSynchronizationInternalException(string strMessage, int sqlErrorCode)
		: base(strMessage)
	{
		m_sqlErrorCode = sqlErrorCode;
	}

	internal ProfileSynchronizationInternalException(string strMessage, bool suppressWatson)
		: base(strMessage)
	{
		m_suppressWatson = suppressWatson;
	}
}
