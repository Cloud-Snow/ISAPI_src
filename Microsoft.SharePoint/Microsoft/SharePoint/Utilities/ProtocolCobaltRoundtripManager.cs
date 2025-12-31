using Cobalt;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Utilities;

internal class ProtocolCobaltRoundtripManager : CobaltRoundtripManager
{
	private readonly bool _useLegacyProtocolErrorMode;

	private readonly ProtocolReader _protocolReader;

	private readonly ProtocolWriter _protocolWriter;

	private ProtocolVersion _protocolVersion;

	private RequestIdTracker _idTracker;

	private bool _deserializedSuccessfully;

	public ProtocolCobaltRoundtripManager(DisposalEscrow disposalEscrow, ProtocolReader protocolReader, ProtocolWriter protocolWriter)
		: base(disposalEscrow)
	{
		_protocolReader = protocolReader;
		_protocolWriter = protocolWriter;
		_useLegacyProtocolErrorMode = true;
		if (protocolReader is XmlProtocolReader)
		{
			base.RequestBatch.RequestDataElementCollection.TrackingGroupIds = true;
			base.RequestBatch.ResponseDataElementCollection.TrackingGroupIds = true;
		}
	}

	protected override void OnPrepareRoundtrip()
	{
		base.RequestBatch.DeserializeInputFromProtocol(_protocolReader, out var context, out _protocolVersion);
		_idTracker = (RequestIdTracker)context;
		_deserializedSuccessfully = true;
		if (_protocolVersion != ProtocolVersion.FssHttp)
		{
			base.RequestBatch.RequestDataElementCollection.TrackingGroupIds = false;
			base.RequestBatch.ResponseDataElementCollection.TrackingGroupIds = false;
		}
	}

	protected override void OnFinishedNormally()
	{
		base.RequestBatch.SerializeOutputToProtocol(_protocolWriter, _protocolVersion, _idTracker);
	}

	protected override void OnFinishedWithHighLevelException(Error error)
	{
		if ((_useLegacyProtocolErrorMode || !_deserializedSuccessfully) && _protocolVersion == ProtocolVersion.FssHttp)
		{
			XmlProtocolWriter xmlProtocolWriter = _protocolWriter as XmlProtocolWriter;
			if (error.ErrorValue == ErrorValue.IrmDocLibarysOnlySupportWebDav)
			{
				FssHttpProtocol.SerializeRoundtripRequestsWithError(base.RequestBatch, error, _idTracker, xmlProtocolWriter.XmlWriter);
			}
			else
			{
				FssHttpProtocol.SerializeRoundtripOutputWithError(error, xmlProtocolWriter.XmlWriter);
			}
			return;
		}
		if (_deserializedSuccessfully)
		{
			OnFinishedNormally();
			return;
		}
		ULS.PerfmonIncrement(PCID.CobaltInvalidSerialization, 1L);
		throw new ErrorException(ErrorValue.InvalidSerialization);
	}
}
