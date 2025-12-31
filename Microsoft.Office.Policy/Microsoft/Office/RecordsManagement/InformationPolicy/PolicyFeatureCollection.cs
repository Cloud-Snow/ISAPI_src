using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>The collection of policy features for the SharePoint server farm.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyFeatureCollection : ICollection, IEnumerable
{
	private class Enumerator : IEnumerator
	{
		private PolicyFeatureCollection m_Base;

		private int m_Index;

		object IEnumerator.Current => m_Base[m_Index];

		internal Enumerator(PolicyFeatureCollection policyFeatureCollection)
		{
			m_Base = policyFeatureCollection;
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

	private PolicyConfigService m_policyConfigService;

	private ArrayList m_FeaturesIds;

	/// <summary>Gets the specified information policy feature.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyFeature" /> object that represents the information policy.</returns>
	/// <param name="Id">The ID of the policy feature to return.</param>
	public PolicyFeature this[string Id]
	{
		get
		{
			if (!m_policyConfigService.m_featuresList.ContainsKey(Id))
			{
				return null;
			}
			string xmlDefinition = m_policyConfigService.m_featuresList[Id];
			return new PolicyFeature(this, xmlDefinition);
		}
	}

	/// <summary>Gets the specified information policy feature.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyFeature" /> object that represents the information policy.</returns>
	/// <param name="index">The index of the policy feature in the collection.</param>
	public PolicyFeature this[int index]
	{
		get
		{
			if (index < 0 || index > m_FeaturesIds.Count)
			{
				return null;
			}
			string id = (string)m_FeaturesIds[index];
			return this[id];
		}
	}

	/// <summary>Gets the number of information policy features in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of policy features.</returns>
	public int Count => m_FeaturesIds.Count;

	/// <summary>Reserved for internal use.</summary>
	public bool IsDirty => false;

	/// <summary>Reserved for internal use.</summary>
	public bool IsSynchronized => false;

	/// <summary>Reserved for internal use.</summary>
	public object SyncRoot => this;

	internal PolicyFeatureCollection()
	{
		m_policyConfigService = SPFarm.Local.Services.GetValue<PolicyConfigService>(PolicyConfigService.ServiceName);
		if (!(m_policyConfigService != null))
		{
			return;
		}
		m_FeaturesIds = new ArrayList();
		foreach (string key in m_policyConfigService.m_featuresList.Keys)
		{
			m_FeaturesIds.Add(key);
		}
	}

	internal bool IsProvisioned()
	{
		return m_policyConfigService != null;
	}

	/// <summary>Add a policy feature to the SharePoint server farm.</summary>
	/// <param name="xmlManifest">An XML representation of the policy feature definition.</param>
	public static void Add(string xmlManifest)
	{
		PolicyConfigService value = SPFarm.Local.Services.GetValue<PolicyConfigService>(PolicyConfigService.ServiceName);
		if (value != null)
		{
			Add(value, fDeferredUpdate: false, xmlManifest);
		}
	}

	internal static void Add(PolicyConfigService service, bool fDeferredUpdate, string xmlManifest)
	{
		if (service == null)
		{
			throw new ArgumentNullException("service");
		}
		PolicyFeature.ValidateManifest(xmlManifest, out var strID);
		if (!service.m_featuresList.ContainsKey(strID))
		{
			service.m_featuresList.Add(strID, xmlManifest);
			if (!fDeferredUpdate)
			{
				service.Update();
			}
			return;
		}
		throw new InvalidOperationException("There is already a policy feature with this id.");
	}

	/// <summary>Deletes the specified information policy feature from the SharePoint server farm.</summary>
	/// <param name="Id">The ID of the policy feature to delete.</param>
	public static void Delete(string Id)
	{
		PolicyConfigService value = SPFarm.Local.Services.GetValue<PolicyConfigService>(PolicyConfigService.ServiceName);
		if (value != null)
		{
			if (!value.m_featuresList.ContainsKey(Id))
			{
				throw new InvalidOperationException("There is no such policy feature.");
			}
			value.m_featuresList.Remove(Id);
			value.Update();
		}
	}

	internal void UpdateItem(string Id, string xmlDefinition)
	{
		m_policyConfigService.m_featuresList.Remove(Id);
		m_policyConfigService.m_featuresList.Add(Id, xmlDefinition);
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
