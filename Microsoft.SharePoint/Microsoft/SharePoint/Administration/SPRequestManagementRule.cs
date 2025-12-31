using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[Guid("425A0057-FA12-45BF-8145-65FFBAF66831")]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPRequestManagementRule
{
	private string m_Name;

	private List<SPRequestManagementRuleCriteria> m_Criteria;

	private int m_ExecutionGroup;

	private DateTime m_Expiration = DateTime.MaxValue;

	private Guid m_ParentId;

	public string Name
	{
		get
		{
			return m_Name;
		}
		set
		{
			m_Name = value;
		}
	}

	public IEnumerable<SPRequestManagementRuleCriteria> Criteria
	{
		get
		{
			if (m_Criteria == null)
			{
				m_Criteria = new List<SPRequestManagementRuleCriteria>();
			}
			return m_Criteria;
		}
		set
		{
			m_Criteria = new List<SPRequestManagementRuleCriteria>(value);
		}
	}

	public int ExecutionGroup
	{
		get
		{
			return m_ExecutionGroup;
		}
		set
		{
			if (value < 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_ExecutionGroup = value;
		}
	}

	public DateTime Expiration
	{
		get
		{
			return m_Expiration;
		}
		set
		{
			m_Expiration = value;
		}
	}

	internal Guid ParentId
	{
		get
		{
			return m_ParentId;
		}
		set
		{
			m_ParentId = value;
		}
	}

	protected SPRequestManagementRule()
	{
	}

	protected SPRequestManagementRule(string displayName)
	{
		m_Name = displayName;
	}

	internal virtual bool EvaluateRule(HttpRequest request)
	{
		bool flag = true;
		if (Expiration < DateTime.Now)
		{
			flag = false;
		}
		else
		{
			foreach (SPRequestManagementRuleCriteria criterion in Criteria)
			{
				if (!criterion.EvaluateAgainstRequest(request))
				{
					flag = false;
					break;
				}
			}
		}
		if (flag)
		{
			ULS.SendTraceTag(104642u, ULSCat.msoulscat_WSS_RequestManagement, ULSTraceLevel.Verbose, "Rule '{0}' matched request", Name);
		}
		return flag;
	}

	internal static string GetRuleName(string input)
	{
		return input.ToUpperInvariant();
	}
}
