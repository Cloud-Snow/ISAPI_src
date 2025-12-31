using System;
using System.Globalization;

namespace Microsoft.SharePoint;

internal class SPFileVersionEvent
{
	private SPFile m_file;

	private int m_id;

	private int m_versionId;

	private SPFileVersionEventType m_type;

	private SPUser m_user;

	private int m_userId;

	private DateTime m_time;

	public int ID => m_id;

	public SPFile File => m_file;

	public int VersionId => m_versionId;

	public SPFileVersionEventType Type => m_type;

	public DateTime Time => m_time;

	public SPUser User
	{
		get
		{
			if (m_user == null && m_userId > 0)
			{
				m_user = File.Web.SiteUsers.GetByIDNoThrow(m_userId);
			}
			return m_user;
		}
	}

	internal int UserId => m_userId;

	public SPFileVersionEvent(int id, SPFile file, int verisonId, SPFileVersionEventType type, int userId, DateTime time)
	{
		m_id = id;
		m_file = file;
		m_versionId = verisonId;
		m_type = type;
		m_userId = userId;
		m_time = time.ToUniversalTime();
	}

	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "[SPFileVersionEvent ID = {0}, Type={1}]", new object[2] { ID, Type });
	}
}
