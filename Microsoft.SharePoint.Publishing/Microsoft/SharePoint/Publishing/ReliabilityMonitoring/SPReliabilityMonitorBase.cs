using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Publishing.ReliabilityMonitoring;

internal abstract class SPReliabilityMonitorBase : IDisposable
{
	protected readonly string scenarioName;

	protected readonly uint startTag;

	protected readonly uint successTag;

	private readonly PCIDBase startCounter;

	private readonly PCIDBase successCounter;

	protected uint expectedFailureTag;

	protected uint unexpectedFailureTag;

	protected string expectedFailureMessage = "Expected failure occured";

	protected string unexpectedFailureMessage = "Unexpected failure occured";

	private bool hadSuccess;

	private bool hadExpectedFailure;

	private bool hadUnexpectedFailure;

	private bool disposed;

	private readonly SPLogType logType;

	private Dictionary<string, object> startProperties;

	private Dictionary<string, object> successProperties;

	private Dictionary<string, object> expectedFailureProperties;

	private Dictionary<string, object> unexpectedFailureProperties;

	private Stopwatch watch;

	private readonly string userAgent;

	public string UserLogin { get; set; }

	public Guid SiteSubscriptionId { get; set; }

	protected internal SPReliabilityMonitorBase(string scenarioName, uint startTag, uint successTag, uint unexpectedFailureTag, SPLogType logType = SPLogType.Engagement, Dictionary<string, object> properties = null)
		: this(scenarioName, startTag, successTag, unexpectedFailureTag, null, null, logType, properties)
	{
	}

	protected internal SPReliabilityMonitorBase(string scenarioName, uint startTag, uint successTag, uint unexpectedFailureTag, PCIDBase startCounter, PCIDBase successCounter, SPLogType logType = SPLogType.Engagement, Dictionary<string, object> properties = null)
	{
		this.scenarioName = scenarioName;
		this.startTag = startTag;
		this.successTag = successTag;
		this.unexpectedFailureTag = unexpectedFailureTag;
		this.startCounter = startCounter;
		this.successCounter = successCounter;
		this.logType = logType;
		startProperties = properties;
		LogStart();
		watch = Stopwatch.StartNew();
		userAgent = SPUserEngagement.GetUserAgent();
	}

	protected internal SPReliabilityMonitorBase(string scenarioName, uint startTag, uint successTag, uint unexpectedFailureTag, string userLogin, Guid siteSubscriptionID, PCIDBase startCounter = null, PCIDBase successCounter = null, SPLogType logType = SPLogType.Engagement, Dictionary<string, object> properties = null)
		: this(scenarioName, startTag, successTag, unexpectedFailureTag, startCounter, successCounter, logType, properties)
	{
		UserLogin = userLogin;
		SiteSubscriptionId = siteSubscriptionID;
	}

	internal void Success(Dictionary<string, object> properties = null)
	{
		if (hadSuccess)
		{
			LogDuplicateSuccessCallsMessage(properties);
			return;
		}
		successProperties = properties;
		hadSuccess = true;
	}

	internal void ExpectedFailure(uint tag, Exception ex, Dictionary<string, object> properties = null)
	{
		string message = ((ex != null) ? ex.ToString() : "Null exception was logged");
		ExpectedFailure(tag, message, properties);
	}

	internal void ExpectedFailure(uint tag, [Localizable(false)] string message, Dictionary<string, object> properties = null)
	{
		if (hadExpectedFailure)
		{
			LogDuplicateExpectedFailureCallsMessage(tag, message, properties);
			return;
		}
		hadExpectedFailure = true;
		expectedFailureTag = tag;
		expectedFailureMessage = message;
		expectedFailureProperties = properties;
	}

	internal void UnexpectedFailure(Exception ex, Dictionary<string, object> properties = null)
	{
		UnexpectedFailure(unexpectedFailureTag, ex, properties);
	}

	internal void UnexpectedFailure(uint tag, Exception ex, Dictionary<string, object> properties = null)
	{
		string message = ((ex != null) ? ex.ToString() : "Null exception was logged");
		UnexpectedFailure(tag, message, properties);
	}

	internal void UnexpectedFailure([Localizable(false)] string message, Dictionary<string, object> properties = null)
	{
		UnexpectedFailure(unexpectedFailureTag, message, properties);
	}

	internal void UnexpectedFailure(uint tag, [Localizable(false)] string message, Dictionary<string, object> properties = null)
	{
		if (hadUnexpectedFailure)
		{
			LogDuplicateUnexpectedFailureCallsMessage(tag, message, properties);
			return;
		}
		hadUnexpectedFailure = true;
		unexpectedFailureMessage = message;
		unexpectedFailureTag = tag;
		unexpectedFailureProperties = properties;
	}

	public void Dispose()
	{
		watch.Stop();
		if (disposed)
		{
			return;
		}
		disposed = true;
		bool flag = hadExpectedFailure || hadUnexpectedFailure;
		if (flag && hadSuccess)
		{
			LogSuccessAndFailureMessage();
		}
		if (flag)
		{
			if (hadExpectedFailure)
			{
				LogExpectedFailure();
			}
			else
			{
				LogUnexpectedFailure();
			}
		}
		else if (hadSuccess)
		{
			LogSuccess();
		}
		else
		{
			LogUnknownFailure();
		}
	}

	private void LogStart()
	{
		LogStartMessage();
		WriteCore(startTag, UserLogin, SiteSubscriptionId, startProperties, logType, null, userAgent);
		if (startCounter != null)
		{
			ULS.PerfmonIncrement(startCounter, 1L);
		}
	}

	private void LogSuccess()
	{
		LogSuccessMessage();
		WriteCore(successTag, UserLogin, SiteSubscriptionId, successProperties, logType, watch.ElapsedMilliseconds, userAgent);
		if (successCounter != null)
		{
			ULS.PerfmonIncrement(successCounter, 1L);
		}
	}

	private void LogExpectedFailure()
	{
		LogExpectedFailureMessage();
		WriteCore(expectedFailureTag, UserLogin, SiteSubscriptionId, expectedFailureProperties, logType, watch.ElapsedMilliseconds, userAgent);
		if (successCounter != null)
		{
			ULS.PerfmonIncrement(successCounter, 1L);
		}
	}

	private void LogUnexpectedFailure()
	{
		WriteCore(unexpectedFailureTag, UserLogin, SiteSubscriptionId, unexpectedFailureProperties, logType, watch.ElapsedMilliseconds, userAgent);
		LogUnexpectedExpectedFailureMessage();
	}

	private void LogUnknownFailure()
	{
		WriteCore(unexpectedFailureTag, UserLogin, SiteSubscriptionId, startProperties, logType, watch.ElapsedMilliseconds, userAgent);
		LogUnknownFailureMessage();
	}

	protected abstract void LogStartMessage();

	protected abstract void LogSuccessMessage();

	protected abstract void LogExpectedFailureMessage();

	protected abstract void LogUnexpectedExpectedFailureMessage();

	protected abstract void LogUnknownFailureMessage();

	protected abstract void LogSuccessAndFailureMessage();

	protected abstract void LogDuplicateSuccessCallsMessage(Dictionary<string, object> properties = null);

	protected abstract void LogDuplicateExpectedFailureCallsMessage(uint tag, [Localizable(false)] string message, Dictionary<string, object> properties = null);

	protected abstract void LogDuplicateUnexpectedFailureCallsMessage(uint tag, [Localizable(false)] string message, Dictionary<string, object> properties = null);

	internal static void WriteStartTag(uint tag, string devCommentIgnored, string userLogin = null, Guid siteSubscriptionId = default(Guid), SPLogType logType = SPLogType.Engagement, Dictionary<string, object> properties = null, string userAgent = null)
	{
		WriteCore(tag, userLogin, siteSubscriptionId, properties, logType, null, userAgent);
	}

	internal static void WriteSuccessTag(uint tag, string devCommentIgnored, string userLogin = null, Guid siteSubscriptionId = default(Guid), SPLogType logType = SPLogType.Engagement, Dictionary<string, object> properties = null, string userAgent = null)
	{
		WriteCore(tag, userLogin, siteSubscriptionId, properties, logType, null, userAgent);
	}

	internal static void WriteFailureTag(uint tag, string devCommentIgnored, string userLogin = null, Guid siteSubscriptionId = default(Guid), SPLogType logType = SPLogType.Engagement, Dictionary<string, object> properties = null, string userAgent = null)
	{
		WriteCore(tag, userLogin, siteSubscriptionId, properties, logType, null, userAgent);
	}

	internal static void WriteUsageTag(uint tag, string devCommentIgnored, string userLogin = null, Guid siteSubscriptionId = default(Guid), Dictionary<string, object> properties = null, string userAgent = null)
	{
		WriteCore(tag, userLogin, siteSubscriptionId, properties, SPLogType.Engagement, null, userAgent);
	}

	private static void WriteCore(uint tag, string userLogin = null, Guid siteSubscriptionId = default(Guid), Dictionary<string, object> properties = null, SPLogType logType = SPLogType.Engagement, long? duration = null, string userAgent = null)
	{
		SPUserEngagement.WriteLogInternal(TaggingUtilities.GetTagFromiTag(tag), userLogin, siteSubscriptionId, properties, logType, duration, "Reliability", userAgent);
	}

	internal static void WriteRawTag(uint tag)
	{
		WriteCore(tag);
	}
}
