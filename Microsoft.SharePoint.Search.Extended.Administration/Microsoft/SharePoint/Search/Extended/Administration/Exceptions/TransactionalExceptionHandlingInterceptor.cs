using System;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.Exceptions;

internal interface TransactionalExceptionHandlingInterceptor : ExceptionHandlingInterceptor
{
	T ExecuteSerializable<T>(Func<T> target);
}
