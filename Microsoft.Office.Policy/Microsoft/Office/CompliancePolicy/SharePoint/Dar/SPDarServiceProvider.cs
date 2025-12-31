using System;
using Microsoft.Office.CompliancePolicy.Dar;
using Microsoft.Office.CompliancePolicy.Monitor;
using Microsoft.Office.CompliancePolicy.SharePoint.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Dar;

public class SPDarServiceProvider : DarServiceProvider
{
	private SPContentDatabase contentDatabase;

	private SPJobState jobState;

	private SPDarTaskQueue darTaskQueue;

	private SPDarTaskAggregateProvider darTaskAggregateProvider;

	private SPDarTaskFactory darTaskFactory;

	private SPPerfCounterProvider spPerformanceCounter;

	public SPDarServiceProvider(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		if (contentDatabase == null)
		{
			throw new ArgumentNullException("contentDatabase");
		}
		if (jobState == null)
		{
			ULS.SendTraceTag(4842240u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Initializing Dar Service Provider with null JobState.");
		}
		this.contentDatabase = contentDatabase;
		this.jobState = jobState;
	}

	protected override DarTaskQueue CreateDarTaskQueue()
	{
		if (darTaskQueue == null)
		{
			darTaskQueue = new SPDarTaskQueue(contentDatabase);
		}
		return darTaskQueue;
	}

	protected override DarTaskAggregateProvider CreateDarTaskAggregateProvider()
	{
		if (darTaskAggregateProvider == null)
		{
			darTaskAggregateProvider = new SPDarTaskAggregateProvider(contentDatabase.WebApplication);
		}
		return darTaskAggregateProvider;
	}

	protected override DarTaskFactory CreateDarTaskFactory()
	{
		if (darTaskFactory == null)
		{
			darTaskFactory = new SPDarTaskFactory(contentDatabase);
		}
		return darTaskFactory;
	}

	protected override DarWorkloadHost CreateDarWorkloadHost()
	{
		return new SPDarWorkloadHost(jobState);
	}

	protected override ExecutionLog CreateExecutionLog()
	{
		return new SPExecutionLog();
	}

	protected override PerfCounterProvider CreatePerformanceCounter()
	{
		if (spPerformanceCounter == null)
		{
			spPerformanceCounter = new SPPerfCounterProvider(contentDatabase.WebApplication.Name, contentDatabase.WebApplication.Id);
		}
		return spPerformanceCounter;
	}

	protected override IMonitoringNotification CreateAlertProvider()
	{
		return MonitoringEventPublisher.Instance;
	}
}
