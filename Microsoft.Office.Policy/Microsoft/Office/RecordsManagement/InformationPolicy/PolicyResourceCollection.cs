using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>Represents the collection of policy resources available to a specified policy feature.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyResourceCollection : ICollection, IEnumerable
{
	private class Enumerator : IEnumerator
	{
		private PolicyResourceCollection m_Base;

		private int m_Index;

		object IEnumerator.Current => m_Base[m_Index];

		internal Enumerator(PolicyResourceCollection policyResourceCollection)
		{
			m_Base = policyResourceCollection;
			m_Index = -1;
		}

		bool IEnumerator.MoveNext()
		{
			m_Index++;
			if (m_Base.IsDirty)
			{
				throw new InvalidOperationException("Collection was modified; enumeration operation may not execute.");
			}
			return m_Index < m_Base.Count;
		}

		void IEnumerator.Reset()
		{
			m_Index = -1;
		}
	}

	private string m_featureId;

	private PolicyConfigService m_policyConfigService;

	private SortedList m_SortedList;

	/// <summary>Gets the specified information policy resource.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyResource" /> object that represents the policy resource.</returns>
	/// <param name="Id">The identifier (ID) of the policy resource to return.</param>
	public PolicyResource this[string Id]
	{
		get
		{
			if (!m_policyConfigService.m_resourcesList.ContainsKey(Id))
			{
				return null;
			}
			string xmlDefinition = m_policyConfigService.m_resourcesList[Id];
			return new PolicyResource(this, xmlDefinition);
		}
	}

	/// <summary>Gets the specified information policy resource.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyResource" /> object that represents the policy resource.</returns>
	/// <param name="index">The index of the policy resource in the collection.</param>
	public PolicyResource this[int index]
	{
		get
		{
			if (index < 0 || index > m_SortedList.Count)
			{
				return null;
			}
			string id = (string)m_SortedList.GetByIndex(index);
			return this[id];
		}
	}

	/// <summary>Gets the number of information policy resources in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of policy resources.</returns>
	public int Count => m_SortedList.Count;

	/// <summary>Reserved for internal use.</summary>
	public bool IsDirty => false;

	/// <summary>Reserved for internal use.</summary>
	public bool IsSynchronized => false;

	/// <summary>Reserved for internal use.</summary>
	public object SyncRoot => this;

	internal PolicyResourceCollection(string featureId)
	{
		m_featureId = featureId;
		m_policyConfigService = SPFarm.Local.Services.GetValue<PolicyConfigService>(PolicyConfigService.ServiceName);
		if (!(m_policyConfigService != null))
		{
			return;
		}
		m_SortedList = new SortedList();
		foreach (string value in m_policyConfigService.m_resourcesList.Values)
		{
			PolicyResource policyResource = new PolicyResource(null, value);
			if (policyResource.FeatureId == m_featureId)
			{
				m_SortedList.Add(policyResource.Id, policyResource.Id);
			}
		}
	}

	/// <summary>Adds the specified policy resource to the resource collection for this policy feature.</summary>
	/// <param name="xmlManifest">An XML representation of the policy resource definition.</param>
	public static void Add(string xmlManifest)
	{
		PolicyConfigService value = SPFarm.Local.Services.GetValue<PolicyConfigService>(PolicyConfigService.ServiceName);
		if (value != null)
		{
			Add(value, fDeferredUpdate: false, xmlManifest);
		}
	}

	public static void Add(PolicyConfigService service, bool fDeferredUpdate, string xmlManifest)
	{
		if (service == null)
		{
			throw new ArgumentNullException("service");
		}
		PolicyResource.ValidateManifest(xmlManifest, out var strID);
		if (!service.m_resourcesList.ContainsKey(strID))
		{
			service.m_resourcesList.Add(strID, xmlManifest);
			if (!fDeferredUpdate)
			{
				service.Update();
			}
			return;
		}
		throw new InvalidOperationException("There is already a policy resource with this id.");
	}

	/// <summary>Deletes the specified information policy resource.</summary>
	/// <param name="Id">The ID of the policy resource to delete.</param>
	public static void Delete(string Id)
	{
		PolicyConfigService value = SPFarm.Local.Services.GetValue<PolicyConfigService>(PolicyConfigService.ServiceName);
		if (value != null)
		{
			if (!value.m_resourcesList.ContainsKey(Id))
			{
				throw new InvalidOperationException("There is no such policy resource.");
			}
			value.m_resourcesList.Remove(Id);
			value.Update();
		}
	}

	internal void UpdateItem(string Id, string xmlDefinition)
	{
		m_policyConfigService.m_resourcesList.Remove(Id);
		m_policyConfigService.m_resourcesList.Add(Id, xmlDefinition);
		m_policyConfigService.Update();
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="array">Reserved for internal use.</param>
	/// <param name="index">Reserved for internal use.</param>
	public void CopyTo(Array array, int index)
	{
		if (array == null)
		{
			throw new ArgumentNullException("array");
		}
		if (array.Rank != 1 || Count + index > array.Length)
		{
			throw new ArgumentException("array");
		}
		for (int i = 0; i < Count; i++)
		{
			array.SetValue(this[i], index + i);
		}
	}

	/// <summary>Gets the enumerator for the collection.</summary>
	public IEnumerator GetEnumerator()
	{
		return new Enumerator(this);
	}
}
