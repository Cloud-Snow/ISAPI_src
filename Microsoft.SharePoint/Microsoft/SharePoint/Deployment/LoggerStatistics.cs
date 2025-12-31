namespace Microsoft.SharePoint.Deployment;

internal sealed class LoggerStatistics
{
	private uint m_Errors;

	private uint m_Warnings;

	private uint m_Others;

	private long m_bytesProcessed;

	public uint Errors => m_Errors;

	public uint Warnings => m_Warnings;

	public uint Others => m_Others;

	public uint Total
	{
		get
		{
			uint num = Errors + Warnings;
			if (num < Errors || num < Warnings)
			{
				num = uint.MaxValue;
			}
			uint num2 = num;
			num += Others;
			if (num < Others || num < num2)
			{
				num = uint.MaxValue;
			}
			return num;
		}
	}

	public long ByteProcessed => m_bytesProcessed;

	public long FilesCreated { get; private set; }

	public void IncrementErrors()
	{
		Increment(ref m_Errors);
	}

	public void IncrementWarnings()
	{
		Increment(ref m_Warnings);
	}

	public void IncrementOthers()
	{
		Increment(ref m_Others);
	}

	public void AddToByteProcessed(long bytes)
	{
		m_bytesProcessed += bytes;
	}

	public void IncrementFile()
	{
		FilesCreated++;
	}

	internal void Reset()
	{
		m_Warnings = 0u;
		m_Errors = 0u;
		m_Others = 0u;
	}

	private static void Increment(ref uint value)
	{
		if (value < uint.MaxValue)
		{
			value++;
		}
	}
}
