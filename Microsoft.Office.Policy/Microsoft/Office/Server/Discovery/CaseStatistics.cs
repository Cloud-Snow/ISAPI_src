using System;
using System.Text;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Discovery;

internal class CaseStatistics
{
	private const string CaseStatisticsPropertyKey = "DiscoveryCaseStatistics";

	private const char Separator = ';';

	private SPWeb m_caseWeb;

	private int[] m_sourceStatuses;

	private int[] m_exportStatuses;

	private bool initialized;

	private bool ignoreWrite;

	internal bool IgnoreWrite
	{
		set
		{
			ignoreWrite = value;
		}
	}

	internal CaseStatistics(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		m_caseWeb = web;
		initialized = false;
		ignoreWrite = false;
	}

	internal int GetSourceStatusCount(DiscoveryStatus status)
	{
		EnsureInitialized();
		return m_sourceStatuses[(int)status];
	}

	internal void IncrementSourceStatusCount(DiscoveryStatus status)
	{
		EnsureInitialized();
		m_sourceStatuses[(int)status] = m_sourceStatuses[(int)status] + 1;
	}

	internal void DecrementSourceStatusCount(DiscoveryStatus status)
	{
		EnsureInitialized();
		m_sourceStatuses[(int)status] = m_sourceStatuses[(int)status] - 1;
	}

	internal int GetExportStatusCount(ExportStatus status)
	{
		EnsureInitialized();
		return m_exportStatuses[(int)status];
	}

	internal void IncrementExportStatusCount(ExportStatus status)
	{
		EnsureInitialized();
		m_exportStatuses[(int)status] = m_exportStatuses[(int)status] + 1;
	}

	internal void DecrementExportStatusCount(ExportStatus status)
	{
		EnsureInitialized();
		m_exportStatuses[(int)status] = m_exportStatuses[(int)status] - 1;
	}

	internal void WriteStatistics()
	{
		if (ignoreWrite || !initialized)
		{
			return;
		}
		StringBuilder serializedData = new StringBuilder();
		bool flag = true;
		foreach (DiscoveryStatus value in Enum.GetValues(typeof(DiscoveryStatus)))
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				serializedData.Append(';');
			}
			serializedData.Append(m_sourceStatuses[(int)value]);
		}
		foreach (ExportStatus value2 in Enum.GetValues(typeof(ExportStatus)))
		{
			serializedData.Append(';');
			serializedData.Append(m_exportStatuses[(int)value2]);
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(m_caseWeb.Site.ID);
			SPWeb sPWeb = sPSite.OpenWeb(m_caseWeb.ID);
			sPWeb.AllowUnsafeUpdates = true;
			sPWeb.Properties["DiscoveryCaseStatistics"] = serializedData.ToString();
			sPWeb.Properties.Update();
		});
	}

	private void EnsureInitialized()
	{
		if (initialized)
		{
			return;
		}
		int length = Enum.GetValues(typeof(DiscoveryStatus)).Length;
		int length2 = Enum.GetValues(typeof(ExportStatus)).Length;
		m_sourceStatuses = new int[length];
		m_exportStatuses = new int[length2];
		if (m_caseWeb.Properties.ContainsKey("DiscoveryCaseStatistics"))
		{
			string text = m_caseWeb.Properties["DiscoveryCaseStatistics"];
			char[] separator = new char[1] { ';' };
			string[] array = text.Split(separator);
			if (array.Length != length + length2)
			{
				InitializeToZeros();
			}
			else
			{
				for (int i = 0; i <= 1; i++)
				{
					foreach (DiscoveryStatus value in Enum.GetValues(typeof(DiscoveryStatus)))
					{
						if (int.TryParse(array[(int)value], out var result))
						{
							m_sourceStatuses[(int)value] = result;
							continue;
						}
						InitializeToZeros();
						break;
					}
					foreach (ExportStatus value2 in Enum.GetValues(typeof(ExportStatus)))
					{
						if (int.TryParse(array[(int)(value2 + length)], out var result2))
						{
							m_exportStatuses[(int)value2] = result2;
							continue;
						}
						InitializeToZeros();
						break;
					}
				}
			}
		}
		else
		{
			InitializeToZeros();
		}
		initialized = true;
	}

	private void InitializeToZeros()
	{
		for (int i = 0; i < m_sourceStatuses.Length; i++)
		{
			m_sourceStatuses[i] = 0;
		}
		for (int j = 0; j < m_exportStatuses.Length; j++)
		{
			m_exportStatuses[j] = 0;
		}
	}
}
