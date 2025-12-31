using System.Runtime.InteropServices;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

[Guid("DABA3581-5CFA-4FCE-B464-00CC8EF40E07")]
internal class RepartitionInfo : SPPersistedObject, Microsoft.Office.Server.Search.Administration.Topology.IRepartitionInfo
{
	private const string ObjectName = "RepartitionInfo";

	[Persisted]
	private bool _cancelingRepartitioning;

	[Persisted]
	private bool _ongoingRepartitioning;

	public bool IsRepartitioningCanceling => _cancelingRepartitioning;

	public bool IsRepartitioningOngoing => _ongoingRepartitioning;

	public RepartitionInfo()
	{
	}

	private RepartitionInfo(SPPersistedObject parent)
		: base("RepartitionInfo", parent)
	{
		_cancelingRepartitioning = false;
		_ongoingRepartitioning = false;
	}

	public static Microsoft.Office.Server.Search.Administration.Topology.RepartitionInfo GetInstance(SearchServiceApplication searchServiceApplication)
	{
		Microsoft.Office.Server.Search.Administration.Topology.RepartitionInfo repartitionInfo = searchServiceApplication.GetChild<Microsoft.Office.Server.Search.Administration.Topology.RepartitionInfo>("RepartitionInfo");
		if (repartitionInfo == null)
		{
			repartitionInfo = new Microsoft.Office.Server.Search.Administration.Topology.RepartitionInfo(searchServiceApplication);
			repartitionInfo.Update();
		}
		return repartitionInfo;
	}

	public void SetCancelingRepartitioning()
	{
		_cancelingRepartitioning = true;
		Update();
	}

	public void ResetCancelingRepartitioning()
	{
		_cancelingRepartitioning = false;
		Update();
	}

	public void SetOngoingRepartitioning()
	{
		_ongoingRepartitioning = true;
		Update();
	}

	public void ResetOngoingRepartitioning()
	{
		_ongoingRepartitioning = false;
		Update();
	}
}
