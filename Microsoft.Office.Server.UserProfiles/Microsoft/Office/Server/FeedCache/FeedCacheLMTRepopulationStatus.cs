using System;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.FeedCache;

[DataContract]
internal class FeedCacheLMTRepopulationStatus
{
	[DataMember]
	private DateTime m_EarliestDateTimeForPopulation;

	internal DateTime Earliest => m_EarliestDateTimeForPopulation;

	[DataMember]
	internal int CurrentDelegateIndex { get; set; }

	[DataMember]
	internal bool IsFullRepopulation { get; set; }

	[DataMember]
	internal DateTime LastSuccessfullRunTime { get; set; }

	internal FeedCacheLMTRepopulationStatus(TimeSpan cacheLMTTTL, bool fullRepopulation, DateTime lastSuccessfullRunTime)
	{
		CurrentDelegateIndex = 0;
		m_EarliestDateTimeForPopulation = DateTime.UtcNow.Subtract(cacheLMTTTL);
		IsFullRepopulation = fullRepopulation;
		LastSuccessfullRunTime = lastSuccessfullRunTime;
		ULS.SendTraceTag(2166987u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "FeedCacheLMTRepopulationStatus(): Initialized with Earliest: {0}, Full Repop: {1}, Last run time: {2}", Earliest, IsFullRepopulation, LastSuccessfullRunTime);
	}

	internal FeedCacheLMTRepopulationStatus(Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus oldStatus)
	{
		CurrentDelegateIndex = oldStatus.CurrentDelegateIndex;
		m_EarliestDateTimeForPopulation = oldStatus.m_EarliestDateTimeForPopulation;
		IsFullRepopulation = oldStatus.IsFullRepopulation;
		LastSuccessfullRunTime = oldStatus.LastSuccessfullRunTime;
		ULS.SendTraceTag(2166988u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "FeedCacheLMTRepopulationStatus(): Initialized using old status with Earliest: {0}, Full Repop: {1}, Last run time: {2}", Earliest, IsFullRepopulation, LastSuccessfullRunTime);
	}
}
