using System.ServiceModel;

namespace Microsoft.SharePoint.Client.EventReceivers;

[ServiceContract(Namespace = "http://schemas.microsoft.com/sharepoint/remoteapp/")]
public interface IRemoteEventService
{
	[OperationContract]
	SPRemoteEventResult ProcessEvent(SPRemoteEventProperties properties);

	[OperationContract(IsOneWay = true)]
	void ProcessOneWayEvent(SPRemoteEventProperties properties);
}
