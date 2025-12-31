using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;

namespace Microsoft.SharePoint.Search.Extended.Administration.Keywords;

internal abstract class AbstractKeyValueContextExpressionImplWCF : AbstractContextExpressionImplWCF, KeyValueAtomicContextExpression, AtomicContextExpression, ContextExpression, Describable, Identifiable
{
	private string key;

	private string value;

	public string Key
	{
		get
		{
			return key;
		}
		set
		{
			key = value;
		}
	}

	public string Value
	{
		get
		{
			return value;
		}
		set
		{
			this.value = value;
		}
	}

	public string Description
	{
		get
		{
			return Name;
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
			return key;
		}
		set
		{
			throw new AdminException(ErrorCodeRes.KeywordInvalidOperationError, "SetName");
		}
	}

	protected abstract bool doEvaluate(QueryContext qc, string key, string value);

	protected AbstractKeyValueContextExpressionImplWCF(Context c, ServiceLocator<KeywordService> serviceLocator, long id, string key, string value, ExpressionTypes type, AggregateContextExpression parent)
		: base(c, serviceLocator, id, DateTime.Now, type, parent)
	{
		this.key = key;
		this.value = value;
	}

	public bool Evaluate(QueryContext qc)
	{
		if (qc == null)
		{
			throw new ArgumentNullException("The query context cannot be null");
		}
		return doEvaluate(qc, key, value);
	}
}
