using System;

namespace Microsoft.Office.Server.Search.Analytics;

internal class AnalyticsJobBaseWrapper : Microsoft.Office.Server.Search.Analytics.IAnalyticsJobBaseWrapper
{
	private AnalyticsJobBase job;

	private Microsoft.Office.Server.Search.Analytics.IAnalyticsJobBaseWrapper mock;

	public DateTime ProvisionTime
	{
		get
		{
			if (!(job != null))
			{
				return mock.ProvisionTime;
			}
			return job.ProvisionTime;
		}
	}

	public DateTime LastRunCompletedStartTime
	{
		get
		{
			if (!(job != null))
			{
				return mock.LastRunCompletedStartTime;
			}
			return job.LastRunCompletedStartTime;
		}
	}

	public DateTime CurrentRunStartTime
	{
		get
		{
			if (!(job != null))
			{
				return mock.CurrentRunStartTime;
			}
			return job.CurrentRunStartTime;
		}
	}

	public DateTime NextScheduledRun
	{
		get
		{
			if (!(job != null))
			{
				return mock.NextScheduledRun;
			}
			return job.NextScheduledRun;
		}
		set
		{
			if (mock != null)
			{
				mock.NextScheduledRun = value;
			}
		}
	}

	public TimeSpan SchedulingInterval
	{
		get
		{
			if (!(job != null))
			{
				return mock.SchedulingInterval;
			}
			return job.SchedulingInterval;
		}
		set
		{
			if (mock != null)
			{
				mock.SchedulingInterval = value;
			}
		}
	}

	public TimeSpan SchedulingStartTime
	{
		get
		{
			if (!(job != null))
			{
				return mock.SchedulingStartTime;
			}
			return job.SchedulingStartTime;
		}
		set
		{
			if (mock != null)
			{
				mock.SchedulingStartTime = value;
			}
		}
	}

	public AnalyticsJobBaseWrapper(AnalyticsJobBase job)
	{
		this.job = job;
	}

	public AnalyticsJobBaseWrapper(Microsoft.Office.Server.Search.Analytics.IAnalyticsJobBaseWrapper mock)
	{
		this.mock = mock;
	}
}
