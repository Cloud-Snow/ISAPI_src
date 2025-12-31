using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

internal interface ExceptionTranslator
{
	void TranslateException(Exception e);

	void TranslateException(Exception e, string errorCode, params string[] values);
}
