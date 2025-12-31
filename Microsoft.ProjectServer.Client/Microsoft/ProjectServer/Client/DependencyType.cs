namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the type of dependency to establish between two tasks.</summary>
public enum DependencyType
{
	/// <summary>Value=0. Finish to finish (FF) task link type. The successor task B cannot finish until the predecessor task A finishes.</summary>
	FinishFinish,
	/// <summary>Value=1. This is the default value. Finish to start (FS) task link type. The predecessor task A must finish before the successor task B can start.</summary>
	FinishStart,
	/// <summary>Value=2. Start to finish (SF) task link type. The predecessor task A must start before the successor task B finishes. This is the least common of the four dependency types.</summary>
	StartFinish,
	/// <summary>Value=3. Start to start (SS) task link type. The successor task B cannot start until the predecessor task A starts.</summary>
	StartStart
}
