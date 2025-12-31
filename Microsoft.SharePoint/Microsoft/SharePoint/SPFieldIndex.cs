using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPFieldIndex
{
	private SPFieldIndexCollection m_parent;

	private ArrayList m_arrFieldIds;

	private Guid m_guidId;

	public Guid Id => m_guidId;

	public int FieldCount
	{
		get
		{
			if (m_arrFieldIds == null)
			{
				return 1;
			}
			return m_arrFieldIds.Count;
		}
	}

	internal SPFieldIndex(SPFieldIndexCollection parent, Guid idIndex, ArrayList arrFields)
	{
		m_parent = parent;
		m_arrFieldIds = arrFields;
		m_guidId = idIndex;
	}

	public Guid GetField(int index)
	{
		int fieldCount = FieldCount;
		if (index < 0 || index >= fieldCount)
		{
			throw new ArgumentOutOfRangeException();
		}
		if (fieldCount == 1)
		{
			return Id;
		}
		return (Guid)m_arrFieldIds[index];
	}

	public void Delete()
	{
		m_parent.Delete(m_guidId);
	}
}
