using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Defines methods that assist with localization.</summary>
public interface IExceptionHelper : ISerializable
{
	/// <summary>Returns the localized exception message.</summary>
	/// <returns>The localized exception message.</returns>
	/// <param name="tag">The standard exception message tag.</param>
	string GetLocalizedMessage(StandardExceptionMessageTags tag);

	/// <summary>Traces the exception message.</summary>
	/// <param name="message">The localized exception message.</param>
	void TraceMessage(string message);

	/// <summary>Logs the exception event.</summary>
	/// <param name="message">The localized exception message.</param>
	void LogEvent(string message);
}
