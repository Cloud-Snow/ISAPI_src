using System;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.InformationPolicy;

/// <summary>Contains the collections of policy and policy features for a site collection.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PolicyCatalog
{
	private SPSite m_site;

	private PolicyCollection m_policyCollection;

	/// <summary>Gets the collection of information policies for the site collection.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyCollection" /> object that represents the information policies on the site collection.</returns>
	public PolicyCollection PolicyList
	{
		get
		{
			if (m_policyCollection == null)
			{
				m_policyCollection = new PolicyCollection(m_site);
			}
			return m_policyCollection;
		}
	}

	/// <summary>Gets the collection of policy features installed on the SharePoint server farm.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.RecordsManagement.InformationPolicy.PolicyFeatureCollection" /> object that represents the policy features installed on the SharePoint server farm.</returns>
	public static PolicyFeatureCollection FeatureList
	{
		get
		{
			PolicyFeatureCollection policyFeatureCollection = new PolicyFeatureCollection();
			if (policyFeatureCollection.IsProvisioned())
			{
				return policyFeatureCollection;
			}
			return null;
		}
	}

	/// <summary>Constructs a policy catalog for a site collection.</summary>
	/// <param name="site">The site collection on which to construct the policy catalog.</param>
	public PolicyCatalog(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentException();
		}
		m_site = site;
	}
}
