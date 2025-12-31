using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

internal interface ExceptionHandlingInterceptor
{
	ExceptionTranslator Translator { get; }

	void ExecuteVoid(Action target);

	void ExecuteVoid(Action target, string errorCode, params string[] values);

	T Execute<T>(Func<T> target);

	T Execute<T>(Func<T> target, string errorCode, params string[] values);
}
