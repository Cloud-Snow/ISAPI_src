using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Linq.Expressions;

namespace Microsoft.SharePoint.Client;

internal sealed class ClientQueryable<T> : IOrderedQueryable<T>, IOrderedQueryable, IQueryable<T>, IQueryable, IEnumerable<T>, IEnumerable
{
	private Expression m_exp;

	private ClientQueryProvider m_provider;

	public Type ElementType => typeof(T);

	public Expression Expression => m_exp;

	public IQueryProvider Provider => m_provider;

	public ClientQueryable(ClientQueryProvider provider, Expression exp)
	{
		m_provider = provider;
		m_exp = exp;
	}

	public IEnumerator<T> GetEnumerator()
	{
		return Provider.Execute<IEnumerable<T>>(Expression).GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return Provider.Execute<IEnumerable>(Expression).GetEnumerator();
	}
}
