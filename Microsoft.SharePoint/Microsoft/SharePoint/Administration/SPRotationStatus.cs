namespace Microsoft.SharePoint.Administration;

public struct SPRotationStatus
{
	private readonly bool _isInRotation;

	private readonly bool _isHealthy;

	public bool IsInRotation => _isInRotation;

	public bool IsHealthy => _isHealthy;

	internal SPRotationStatus(bool isHealthy, bool isInRotation)
	{
		_isInRotation = isInRotation;
		_isHealthy = isHealthy;
	}

	public int ToInt32()
	{
		if (!IsInRotation)
		{
			return 0;
		}
		return 1;
	}
}
