using System;
using System.Collections;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal abstract class AggregateExpressionNodeImplWCF : AbstractContextExpressionImplWCF, AggregateContextExpression, ContextExpression, Describable, Identifiable, ICollection<ContextExpression>, IEnumerable<ContextExpression>, IEnumerable
{
	public int Count => interceptor.Execute(() => base.Service.GetContextExpressionCount(base.Id));

	public bool IsReadOnly => false;

	public string Description
	{
		get
		{
			return WCFAwareDomainObjectFactory.TypeToText(base.Type);
		}
		set
		{
			throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "SetDescription");
		}
	}

	public string Name
	{
		get
		{
			return WCFAwareDomainObjectFactory.TypeToText(base.Type);
		}
		set
		{
			throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "SetName");
		}
	}

	protected AggregateExpressionNodeImplWCF(Context context, ServiceLocator<KeywordService> serviceLocator, long id, ExpressionTypes type, AggregateContextExpression parent)
		: base(context, serviceLocator, id, DateTime.Now, type, parent)
	{
	}

	public bool Evaluate(QueryContext qc)
	{
		if (qc == null)
		{
			throw new ArgumentNullException("The query context cannot be null");
		}
		IEnumerator<ContextExpression> enumerator = GetEnumerator();
		if (!enumerator.MoveNext())
		{
			return true;
		}
		ContextExpression current = enumerator.Current;
		bool flag = current.Evaluate(qc);
		flag = doEvaluate(flag, flag);
		while (enumerator.MoveNext())
		{
			current = enumerator.Current;
			bool currentResult = current.Evaluate(qc);
			flag = doEvaluate(flag, currentResult);
		}
		return flag;
	}

	public IEnumerator<ContextExpression> GetEnumerator()
	{
		List<ContextExpression> list = new List<ContextExpression>();
		IList<ContextExpressionDTO> list2 = interceptor.Execute(() => base.Service.GetContextExpressionTree(base.Id));
		foreach (ContextExpressionDTO item in list2)
		{
			list.Add(domainObjectFactory.CreateContextExpression(item, base.Context, serviceLocator));
		}
		return list.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return GetEnumerator();
	}

	public void Add(ContextExpression item)
	{
		if (base.Type.Equals(ExpressionTypes.NOT) && Count == 1)
		{
			throw new AdminException(ErrorCodeRes.KeywordExpressionNotNodeUsageError);
		}
		if (item is KeyValueAtomicContextExpression)
		{
			KeyValueAtomicContextExpression m = (KeyValueAtomicContextExpression)item;
			interceptor.Execute(() => base.Service.AddContextExpressionAtomicNode(base.Context.Id, base.Id, m.Key, m.Value, m.Type));
			return;
		}
		if (item is AtomicContextExpression)
		{
			throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError);
		}
		AggregateContextExpression aggregateContextExpression = (AggregateContextExpression)item;
		AggregateContextExpression added = (AggregateContextExpression)domainObjectFactory.CreateContextExpression(base.Service.AddContextExpressionAggregateNode(base.Context.Id, base.Id, aggregateContextExpression.Type), base.Context, serviceLocator);
		if (aggregateContextExpression.Count <= 0)
		{
			return;
		}
		IEnumerator<ContextExpression> enumerator = aggregateContextExpression.GetEnumerator();
		while (enumerator.MoveNext())
		{
			ContextExpression child = enumerator.Current;
			if (child is AtomicContextExpression)
			{
				KeyValueAtomicContextExpression c = (KeyValueAtomicContextExpression)child;
				interceptor.Execute(() => base.Service.AddContextExpressionAtomicNode(base.Context.Id, added.Id, c.Key, c.Value, child.Type));
			}
			else
			{
				interceptor.Execute(() => base.Service.AddContextExpressionAggregateNode(base.Context.Id, added.Id, child.Type));
			}
		}
	}

	public void Clear()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.RemoveContextExpressionSubtree(base.Id);
		});
	}

	public bool Contains(ContextExpression item)
	{
		return interceptor.Execute(() => base.Service.ContainsContextExpression(base.Id, item.Id));
	}

	public void CopyTo(ContextExpression[] array, int arrayIndex)
	{
		throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "CopyTo");
	}

	public bool Remove(ContextExpression item)
	{
		return interceptor.Execute(() => base.Service.RemoveContextExpressionSubtreeIncludingParent(item.Id));
	}

	[Obsolete]
	public IList<KeyValueAtomicContextExpression> AddKeyValueExpression(IList<KeyValuePair<string, string>> pairs, ExpressionTypes type)
	{
		if (type == ExpressionTypes.MATCH)
		{
			return AddMatchExpression(pairs);
		}
		throw new ArgumentException("Unsupported ExpressionType: " + Enum.GetName(typeof(ExpressionTypes), type));
	}

	public IList<KeyValueAtomicContextExpression> AddMatchExpression(IList<KeyValuePair<string, string>> pairs)
	{
		IList<KeyValueAtomicContextExpression> list = new List<KeyValueAtomicContextExpression>();
		if (pairs == null)
		{
			throw new ArgumentNullException("The pairs cannot be null");
		}
		foreach (KeyValuePair<string, string> pair in pairs)
		{
			list.Add(AddMatchExpression(pair.Key, pair.Value));
		}
		return list;
	}

	[Obsolete]
	public KeyValueAtomicContextExpression AddKeyValueExpression(string key, string value, ExpressionTypes type)
	{
		if (key == null)
		{
			throw new ArgumentNullException("The key cannot be null");
		}
		if (value == null)
		{
			throw new ArgumentNullException("The value cannot be null");
		}
		if (type == ExpressionTypes.MATCH)
		{
			return AddMatchExpression(key, value);
		}
		throw new ArgumentException("Unsupported ExpressionType: " + Enum.GetName(typeof(ExpressionTypes), type));
	}

	public KeyValueAtomicContextExpression AddMatchExpression(string key, string value)
	{
		if (key == null)
		{
			throw new ArgumentNullException("The key cannot be null");
		}
		if (value == null)
		{
			throw new ArgumentNullException("The value cannot be null");
		}
		if (base.Type.Equals(ExpressionTypes.NOT) && Count == 1)
		{
			throw new AdminException(ErrorCodeRes.KeywordExpressionNotNodeUsageError);
		}
		ContextExpressionDTO dto = interceptor.Execute(() => base.Service.AddContextExpressionAtomicNode(base.Context.Id, base.Id, key, value, ExpressionTypes.MATCH));
		return (KeyValueAtomicContextExpression)domainObjectFactory.CreateContextExpression(dto, base.Context, serviceLocator);
	}

	public AggregateContextExpression AddAndExpression()
	{
		return AddAggregateContextExpression(ExpressionTypes.AND);
	}

	public AggregateContextExpression AddOrExpression()
	{
		return AddAggregateContextExpression(ExpressionTypes.OR);
	}

	public AggregateContextExpression AddNotExpression()
	{
		return AddAggregateContextExpression(ExpressionTypes.NOT);
	}

	public AggregateContextExpression AddAggregateContextExpression(ExpressionTypes t)
	{
		if (base.Type.Equals(ExpressionTypes.NOT) && Count == 1)
		{
			throw new AdminException(ErrorCodeRes.KeywordExpressionNotNodeUsageError);
		}
		ContextExpressionDTO dto = interceptor.Execute(() => base.Service.AddContextExpressionAggregateNode(base.Context.Id, base.Id, t));
		return (AggregateContextExpression)domainObjectFactory.CreateContextExpression(dto, base.Context, serviceLocator);
	}

	protected abstract bool doEvaluate(bool result, bool currentResult);
}
