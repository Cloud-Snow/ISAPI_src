namespace Microsoft.Office.Server.Search.Administration;

internal class CrcInitializer
{
	private Microsoft.Office.Server.Search.Administration.CrcComputation _crc;

	public Microsoft.Office.Server.Search.Administration.CrcComputation Crc => _crc;

	public CrcInitializer()
	{
		_crc = new Microsoft.Office.Server.Search.Administration.CrcComputation();
		_crc.InitInternalTables();
	}
}
