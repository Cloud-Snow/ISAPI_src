using System;
using System.Collections.Generic;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Microfeed;

internal class SPFieldParticipantList : SPFieldMultiColumnValue
{
	private bool m_Distinct;

	private StringComparison m_StringComparitor = StringComparison.Ordinal;

	private int m_MaxSize = int.MaxValue;

	private List<string> Entries => base.ColumnValues;

	private void DoAdd(string s)
	{
		if (!string.IsNullOrWhiteSpace(s) && base.Count < m_MaxSize)
		{
			if (m_Distinct)
			{
				AddDistinct(s);
			}
			else
			{
				base.Add(s);
			}
		}
	}

	private void AddDistinct(string s)
	{
		if (!Entries.Contains(s))
		{
			Entries.Add(s);
		}
	}

	internal bool Contains(string s)
	{
		return IndexOf(s) >= 0;
	}

	internal int Remove(string s)
	{
		if (!RemoveAt(IndexOf(s)))
		{
			return 0;
		}
		return 1;
	}

	internal int IndexOf(string s)
	{
		return Entries.FindIndex((string item) => string.Equals(item, s, m_StringComparitor));
	}

	internal bool RemoveAt(int index)
	{
		if (index >= 0 && index <= base.Count)
		{
			Entries.RemoveAt(index);
			return true;
		}
		return false;
	}

	internal bool Insert(int index, string s)
	{
		if (index >= 0 && index <= base.Count)
		{
			int num = IndexOf(s);
			if (num >= 0)
			{
				if (num == index)
				{
					return true;
				}
				RemoveAt(num);
			}
			Entries.Insert(index, s);
			return true;
		}
		return false;
	}

	internal int InsertFront(string s)
	{
		int num = 0;
		if (Contains(s))
		{
			num = Remove(s);
		}
		Entries.Insert(0, s);
		int num2 = checked(1 - num);
		ULS.SendTraceTag(2364435u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPFieldParticipantList.InsertFront() - {0} {1} added, size {2}, net change {3}.", s, (num > 0) ? "removed and" : string.Empty, Entries.Count, num2);
		return num2;
	}

	internal SPFieldParticipantList(bool distinct, bool nocase)
	{
		m_Distinct = distinct;
		m_StringComparitor = (nocase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
	}

	internal SPFieldParticipantList(string pl, bool distinct, bool nocase)
		: this(distinct, nocase)
	{
		Add(new SPFieldMultiColumnValue(pl));
	}

	internal SPFieldParticipantList(List<string> ls, bool distinct, bool nocase)
		: this(distinct, nocase)
	{
		Add(ls);
	}

	internal int SetMaxSize(int n)
	{
		if (n >= 0)
		{
			m_MaxSize = n;
		}
		return m_MaxSize;
	}

	internal void Add(SPFieldMultiColumnValue mcv)
	{
		if (mcv != null)
		{
			for (int i = 0; i < mcv.Count; i = checked(i + 1))
			{
				DoAdd(mcv[i]);
			}
		}
	}

	internal void Add(List<string> ls)
	{
		if (ls == null || ls.Count <= 0)
		{
			return;
		}
		foreach (string l in ls)
		{
			DoAdd(l);
		}
	}

	internal void Add(Microsoft.Office.Server.Microfeed.SPFieldParticipantList fpl)
	{
		if (fpl != null)
		{
			for (int i = 0; i < fpl.Count; i = checked(i + 1))
			{
				DoAdd(fpl[i]);
			}
		}
	}

	internal new void Add(string s)
	{
		DoAdd(s);
	}

	internal string ToString(int nMaxElements)
	{
		StringBuilder stringBuilder = new StringBuilder();
		int num = 0;
		checked
		{
			for (int i = 0; i < Entries.Count; i++)
			{
				if (num >= nMaxElements)
				{
					break;
				}
				string text = Entries[i];
				if (!string.IsNullOrEmpty(text))
				{
					text = text.Replace(";", ";;");
					stringBuilder.Append(SPFieldMultiColumnValue.Delimiter);
					stringBuilder.Append(text);
					num++;
				}
			}
			if (num > 0)
			{
				stringBuilder.Append(SPFieldMultiColumnValue.Delimiter);
				return stringBuilder.ToString();
			}
			return string.Empty;
		}
	}
}
