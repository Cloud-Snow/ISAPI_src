using System;
using System.ServiceModel;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

internal class ServiceClientExceptionHandlingInterceptor : ExceptionHandlingInterceptor
{
	public ExceptionTranslator Translator { get; private set; }

	public ServiceClientExceptionHandlingInterceptor(ExceptionTranslator translator)
	{
		Translator = translator;
	}

	public void ExecuteVoid(Action target)
	{
		ExecuteVoid(target, null);
	}

	[Obsolete("Use ExecuteVoid(Action) instead")]
	public void ExecuteVoid(Action target, string errorCode, params string[] values)
	{
		try
		{
			try
			{
				using (ImpersonationContext.ConditionalRevertToSelf())
				{
					target();
				}
			}
			catch (CommunicationException)
			{
				using (ImpersonationContext.ConditionalRevertToSelf())
				{
					target();
				}
			}
		}
		catch (Exception e)
		{
			if (errorCode == null)
			{
				Translator.TranslateException(e);
			}
			else
			{
				Translator.TranslateException(e, errorCode, values);
			}
		}
	}

	public T Execute<T>(Func<T> target)
	{
		return Execute(target, null);
	}

	[Obsolete("Use Execute(Func<T>) instead")]
	public T Execute<T>(Func<T> target, string errorCode, params string[] values)
	{
		try
		{
			try
			{
				using (ImpersonationContext.ConditionalRevertToSelf())
				{
					return target();
				}
			}
			catch (CommunicationException)
			{
				using (ImpersonationContext.ConditionalRevertToSelf())
				{
					return target();
				}
			}
		}
		catch (Exception e)
		{
			if (errorCode == null)
			{
				Translator.TranslateException(e);
			}
			else
			{
				Translator.TranslateException(e, errorCode, values);
			}
			return default(T);
		}
	}
}
