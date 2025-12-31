using System.Threading;

namespace AbsBlobStore;

internal class RequestConditions
{
	public int MaxDuration;

	public bool EnableAutoBackoff;

	public bool EnableWriteVerification;

	public bool GetReadBlobInfoOnly;

	public DeleteVerificationLevel DeleteVerificationLevel;

	public bool DisableCapacityWeightedWrites;

	internal CancellationToken MaxDurationToken;

	internal bool SkipCryptoOperations;

	internal bool UseEtagConherencyOnWrite;

	internal bool SerializeNearAndFarRead;

	public RequestConditions(int maxDuration = int.MaxValue, bool enableAutoBackoff = false, bool enableWriteVerification = true, bool getReadBlobInfoOnly = false, DeleteVerificationLevel deleteVerificationLevel = DeleteVerificationLevel.Full, bool disableCapacityWeightedWrites = false)
	{
		MaxDuration = maxDuration;
		EnableAutoBackoff = enableAutoBackoff;
		EnableWriteVerification = enableWriteVerification;
		GetReadBlobInfoOnly = getReadBlobInfoOnly;
		DeleteVerificationLevel = deleteVerificationLevel;
		DisableCapacityWeightedWrites = disableCapacityWeightedWrites;
	}
}
