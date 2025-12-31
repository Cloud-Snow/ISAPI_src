using Cobalt;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint;

internal sealed class PushDisposalEscrow : ThreadLocalStack<PushDisposalEscrow>
{
	public DisposalEscrow Escrow;

	internal static DisposalEscrow Current
	{
		get
		{
			PushDisposalEscrow currentInstance = ThreadLocalStack<PushDisposalEscrow>.CurrentInstance;
			if (currentInstance == null)
			{
				ULS.SendTraceTag(7976461u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "No disposal escrow found on the thread local stack.");
				return null;
			}
			return currentInstance.Escrow;
		}
	}

	public PushDisposalEscrow(DisposalEscrow escrow)
	{
		Escrow = escrow;
	}
}
