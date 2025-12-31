using System.Collections;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>The collection of policy resources types used by a specified policy feature.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyResourceTypeCollection : IEnumerable
{
	private class Enumerator : IEnumerator
	{
		private PolicyResourceTypeCollection m_Base;

		private int m_Index;

		object IEnumerator.Current => m_Base[m_Index];

		internal Enumerator(PolicyResourceTypeCollection policyResourceTypeCollection)
		{
			m_Base = policyResourceTypeCollection;
			m_Index = -1;
		}

		bool IEnumerator.MoveNext()
		{
			m_Index++;
			return m_Index < m_Base.Count;
		}

		void IEnumerator.Reset()
		{
			m_Index = -1;
		}
	}

	private XmlNodeList m_xmlNodeList;

	/// <summary>Gets the specified information policy resource type.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyResourceType" /> object that represents the policy resource.</returns>
	/// <param name="index">The index of the policy resource type in the collection.</param>
	public PolicyResourceType this[int index] => new PolicyResourceType(m_xmlNodeList[index]);

	/// <summary>Gets the number of information policy resource types in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of policy resource types.</returns>
	public int Count => m_xmlNodeList.Count;

	internal PolicyResourceTypeCollection(XmlNodeList xmlNodeList)
	{
		m_xmlNodeList = xmlNodeList;
	}

	/// <summary>Gets the enumerator for the collection.</summary>
	public IEnumerator GetEnumerator()
	{
		return new Enumerator(this);
	}
}
