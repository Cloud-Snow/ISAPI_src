using System.Net;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

internal class UserServiceAvailability : IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.UserServiceAvailability>
{
	public int Status { get; private set; }

	public string Description { get; private set; }

	public UserServiceAvailability(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ServiceAvailability availability)
	{
		Status = (int)availability;
		Description = availability.ToString();
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.UserServiceAvailability ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}
}
