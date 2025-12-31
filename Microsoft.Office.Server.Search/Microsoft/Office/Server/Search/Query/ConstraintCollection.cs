using System.Collections;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Query;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
internal abstract class ConstraintCollection : Microsoft.Office.Server.Search.Query.Constraint, IEnumerable
{
	[DataMember]
	private List<Microsoft.Office.Server.Search.Query.Constraint> m_constraints;

	public int Count => m_constraints.Count;

	public Microsoft.Office.Server.Search.Query.Constraint this[int index] => m_constraints[index];

	internal ConstraintCollection()
	{
		m_constraints = new List<Microsoft.Office.Server.Search.Query.Constraint>();
	}

	public void Add(Microsoft.Office.Server.Search.Query.Constraint constraint)
	{
		m_constraints.Add(constraint);
	}

	public IEnumerator GetEnumerator()
	{
		return m_constraints.GetEnumerator();
	}

	public void Clear()
	{
		m_constraints.Clear();
	}
}
