using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPostDefinitionNameCollection", ServerTypeId = "99650720-BAD2-4D00-80F8-A380FCC9D639", CollectionChildItemType = typeof(string), ValueObject = true)]
[Obsolete("This class is for internal use only", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMicrofeedPostDefnitionNameCollection : IEnumerable<string>, IEnumerable
{
	private List<string> m_Names;

	public int Count => m_Names.Count;

	public SPMicrofeedPostDefnitionNameCollection()
	{
		m_Names = new List<string>();
	}

	[ClientCallable]
	public void AddDefinitionName(string name)
	{
		m_Names.Add(name);
	}

	public bool Contains(string name)
	{
		return m_Names.Contains(name);
	}

	public void Clear()
	{
		m_Names.Clear();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<string> GetEnumerator()
	{
		return m_Names.GetEnumerator();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		return m_Names.GetEnumerator();
	}
}
