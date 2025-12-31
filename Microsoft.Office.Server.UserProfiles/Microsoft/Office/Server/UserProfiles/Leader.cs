using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Leader
{
	private string m_accountName;

	private bool m_valid;

	private string m_managerAccountName;

	private int m_reportCount;

	public string AccountName
	{
		get
		{
			return m_accountName;
		}
		set
		{
			m_accountName = value;
		}
	}

	public bool Valid
	{
		get
		{
			return m_valid;
		}
		set
		{
			m_valid = value;
		}
	}

	public string ManagerAccountName
	{
		get
		{
			return m_managerAccountName;
		}
		set
		{
			m_managerAccountName = value;
		}
	}

	public int ReportCount
	{
		get
		{
			return m_reportCount;
		}
		set
		{
			m_reportCount = value;
		}
	}

	internal Leader()
	{
	}

	internal Leader(string accountName)
	{
		m_accountName = accountName;
	}

	internal Leader(string accountName, bool valid, string managerAccountName, int reportCount)
	{
		m_accountName = accountName;
		m_valid = valid;
		m_managerAccountName = managerAccountName;
		m_reportCount = reportCount;
	}
}
