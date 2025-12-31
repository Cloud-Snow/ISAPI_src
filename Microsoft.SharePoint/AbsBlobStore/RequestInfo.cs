using System;

namespace AbsBlobStore;

internal class RequestInfo
{
	public RequestConditions RequestConditions { get; set; }

	public Guid HostRequestId { get; set; }

	public RequestInfo(RequestConditions requestConditions, Guid hostRequestId)
	{
		RequestConditions = requestConditions ?? new RequestConditions();
		HostRequestId = hostRequestId;
	}
}
