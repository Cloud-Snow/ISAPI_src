using System;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.Server.Discovery.Internal;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Discovery;

public class Custodian
{
	private Case m_parentCase;

	private SPListItem m_custodianItem;

	public string LoginName
	{
		get
		{
			if (m_custodianItem[DlcFieldIds.EDiscoveryUser] is SPFieldUserValue sPFieldUserValue)
			{
				if (sPFieldUserValue.User == null)
				{
					return string.Empty;
				}
				return sPFieldUserValue.User.LoginName;
			}
			if (m_custodianItem[DlcFieldIds.EDiscoveryUser] is string)
			{
				SPFieldUserValue sPFieldUserValue2 = new SPFieldUserValue(m_custodianItem.Web, (string)m_custodianItem[DlcFieldIds.EDiscoveryUser]);
				if (sPFieldUserValue2.User == null)
				{
					return string.Empty;
				}
				return sPFieldUserValue2.User.LoginName;
			}
			return string.Empty;
		}
		set
		{
			m_custodianItem[DlcFieldIds.EDiscoveryUser] = m_custodianItem.Web.EnsureUser(value);
		}
	}

	public string Name
	{
		get
		{
			return m_custodianItem[DlcFieldIds.EDiscoveryName] as string;
		}
		set
		{
			m_custodianItem[DlcFieldIds.EDiscoveryName] = value;
		}
	}

	public string Notes
	{
		get
		{
			return m_custodianItem[DlcFieldIds.EDiscoveryNotes] as string;
		}
		set
		{
			m_custodianItem[DlcFieldIds.EDiscoveryNotes] = value;
		}
	}

	public int Id => m_custodianItem.ID;

	public string CanonicalId => DiscoveryObjectFactory.CreateObjectId(this);

	internal Case ParentCase
	{
		get
		{
			if (m_parentCase == null)
			{
				m_parentCase = new Case(m_custodianItem.Web);
			}
			return m_parentCase;
		}
	}

	internal SPListItem Item => m_custodianItem;

	internal int ItemId => m_custodianItem.ID;

	internal event EventHandler<EventArgs> Created;

	internal event EventHandler<EventArgs> Deleting;

	public Custodian(SPListItem item, Case parentCase)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (item.ParentList.TemplateFeatureId != DlcFeatureIds.EDiscoveryCaseResources)
		{
			throw new ArgumentException("item.ParentList");
		}
		if (!item.ContentTypeId.IsChildOf(DlcContentTypeIds.Custodian))
		{
			throw new ArgumentException("item.ContentTypeId");
		}
		m_custodianItem = item;
		m_parentCase = parentCase;
	}

	public void Update()
	{
		bool flag = false;
		if (m_custodianItem.ID == 0)
		{
			flag = true;
		}
		m_custodianItem.Update();
		if (flag && this.Created != null)
		{
			this.Created(this, new EventArgs());
		}
	}

	internal void Delete()
	{
		if (this.Deleting != null)
		{
			this.Deleting(this, new EventArgs());
		}
		m_custodianItem.Delete();
	}
}
