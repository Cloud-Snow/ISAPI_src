using Cobalt;

namespace Microsoft.SharePoint.Utilities;

internal class RequestBatchCobaltRoundtripManager : CobaltRoundtripManager
{
	public Error HighLevelError { get; private set; }

	public RequestBatchCobaltRoundtripManager(DisposalEscrow disposalEscrow, RequestBatch requestBatch)
		: base(disposalEscrow, requestBatch)
	{
	}

	protected override void OnPrepareRoundtrip()
	{
	}

	protected override void OnFinishedNormally()
	{
	}

	protected override void OnFinishedWithHighLevelException(Error error)
	{
		HighLevelError = error;
	}
}
