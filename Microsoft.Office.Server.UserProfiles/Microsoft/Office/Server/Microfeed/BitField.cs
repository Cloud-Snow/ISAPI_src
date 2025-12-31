using System;

namespace Microsoft.Office.Server.Microfeed;

[Flags]
internal enum BitField : uint
{
	failedRequest = 1u,
	distributedCacheFailure = 2u,
	crossGeoCallMade = 4u,
	entityRepopHappened = 8u,
	entityRepopFailed = 0x10u,
	missingLMTRegionFound = 0x20u,
	entityCleanupHappened = 0x40u,
	invalid = uint.MaxValue
}
