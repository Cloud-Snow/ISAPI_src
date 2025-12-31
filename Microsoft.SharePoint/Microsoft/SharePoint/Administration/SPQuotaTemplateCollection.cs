using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPQuotaTemplate" /> objects.</summary>
[Guid("5A09CC15-125E-412e-8950-F96F7F67235F")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPQuotaTemplateCollection : SPBaseCollection
{
	[Persisted]
	private List<SPQuotaTemplate> m_QuotaTemplates = new List<SPQuotaTemplate>();

	private SPWebService m_Service;

	/// <summary>Gets the number of quota templates in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of templates.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_QuotaTemplates.Count;
		}
	}

	/// <summary>Gets the quota template object at the specified index in the collection. In C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.Administration.SPQuotaTemplateCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPQuotaTemplate" /> object that represents the quota template.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index.</param>
	public SPQuotaTemplate this[int iIndex] => m_QuotaTemplates[iIndex];

	/// <summary>Gets or sets a quota template object with the specified name in the collection. In C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.Administration.SPQuotaTemplateCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPQuotaTemplate" /> object that represents the quota template.</returns>
	/// <param name="name">A string that contains the name.</param>
	public SPQuotaTemplate this[string name]
	{
		get
		{
			if (name == null)
			{
				return null;
			}
			for (int i = 0; i < m_QuotaTemplates.Count; i++)
			{
				if (SPUtility.StsCompareStrings(name, m_QuotaTemplates[i].Name))
				{
					return m_QuotaTemplates[i];
				}
			}
			return null;
		}
		set
		{
			if (SPUtility.StsCompareStrings(SPResource.GetString("NotApplicable"), name))
			{
				throw new SPException(SPResource.GetString("InvalidQuotaTemplateName"));
			}
			SPQuotaTemplate sPQuotaTemplate = null;
			int index = 0;
			for (int i = 0; i < m_QuotaTemplates.Count; i++)
			{
				if (SPUtility.StsCompareStrings(name, m_QuotaTemplates[i].Name))
				{
					sPQuotaTemplate = m_QuotaTemplates[i];
					index = i;
				}
			}
			if (sPQuotaTemplate == null)
			{
				do
				{
					if (value.QuotaID == 0)
					{
						value.QuotaID = (ushort)new Random().Next(1, 65535);
					}
					foreach (SPQuotaTemplate quotaTemplate in m_QuotaTemplates)
					{
						if (quotaTemplate.QuotaID == value.QuotaID)
						{
							value.QuotaID = 0;
						}
					}
				}
				while (value.QuotaID == 0);
				m_QuotaTemplates.Add(value);
			}
			else
			{
				value.QuotaID = sPQuotaTemplate.QuotaID;
				m_QuotaTemplates[index] = value;
			}
			UpdateDB();
		}
	}

	internal override bool IsDirty => false;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPQuotaTemplateCollection" /> class.</summary>
	public SPQuotaTemplateCollection()
	{
	}

	/// <summary>Creates a quota template object in the collection. </summary>
	/// <param name="qt">An <see cref="T:Microsoft.SharePoint.Administration.SPQuotaTemplate" /> object that represents the new quota template.</param>
	public void Add(SPQuotaTemplate qt)
	{
		this[qt.Name] = qt;
	}

	/// <summary>Deletes the quota template object with the specified name from the collection. </summary>
	/// <param name="name">A string that contains the name of the quota template to delete.</param>
	public void Delete(string name)
	{
		SPQuotaTemplate sPQuotaTemplate = this[name];
		if (sPQuotaTemplate != null)
		{
			m_QuotaTemplates.Remove(sPQuotaTemplate);
			UpdateDB();
		}
	}

	/// <summary>Removes all quota template objects from the collection. </summary>
	public void Clear()
	{
		m_QuotaTemplates.Clear();
		UpdateDB();
	}

	internal void SetService(SPWebService svc)
	{
		m_Service = svc;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return m_QuotaTemplates[iIndex];
	}

	internal override void Undirty()
	{
	}

	private void UpdateDB()
	{
		m_Service.Update();
	}
}
