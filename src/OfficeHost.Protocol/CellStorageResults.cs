namespace OfficeHost;

/// <summary>
/// The answer of the cell storage service to a sub-request: its ErrorCode ([MS-FSSHTTP] 2.2.5.6), <c>Success</c> when
/// it succeeded, and its ErrorMessage, which SharePoint sets for some errors (the user who holds the lock of a
/// <c>FileAlreadyLockedOnServer</c>).
/// </summary>
public record CellStorageResult(string ErrorCode, string? ErrorMessage)
{
    public const string Success = "Success";

    public bool Succeeded => ErrorCode == Success;
}

/// <summary>
/// The answer to a join of the shared lock (Coauth JoinCoauthoring, [MS-FSSHTTP] 2.3.3.4).
/// </summary>
/// <param name="LockType">The lock the client now has: <see cref="CellLockType.SchemaLock"/>, the shared lock;
/// <see cref="CellLockType.None"/> when the server gave none, even with <c>Success</c>.</param>
/// <param name="CoauthStatus">Whether the client is alone in the session, or others (Word, Office for the web) are in
/// it too.</param>
/// <param name="TransitionId">The TransitionID of the session, which SharePoint sets to the document's ResourceID.</param>
public sealed record JoinResult(string ErrorCode, string? ErrorMessage, CellLockType LockType, CoauthStatus CoauthStatus, string? TransitionId) :
    CellStorageResult(ErrorCode, ErrorMessage)
{
    /// <summary>
    /// Whether the client holds the lock now: the join succeeded and the server gave it a lock. SharePoint Server 2016
    /// answers <c>Success</c> with <c>LockType</c> <c>None</c> to the joins of a client it dropped from the session,
    /// and the client holds nothing (<see cref="CellStorageClient.HoldsLock"/> is false).
    /// </summary>
    public bool Locked => Succeeded && LockType != CellLockType.None;
}

/// <summary>
/// The answer to <see cref="CellStorageClient.StatusAsync"/>: who is in the session (Coauth GetCoauthoringStatus), and
/// the lock of the document (LockStatus, [MS-FSSHTTP] 2.3.1.50), null when the server does not support LockStatus.
/// </summary>
public sealed record CoauthStatusResult(string ErrorCode, string? ErrorMessage, CoauthStatus CoauthStatus, CellLock? Lock) :
    CellStorageResult(ErrorCode, ErrorMessage);

/// <summary>
/// The lock of a document, as LockStatus answers: its type, its id (the SchemaLockID of the shared lock), and the user
/// who holds it, when the server names one.
/// </summary>
public sealed record CellLock(CellLockType Type, string? Id, string? LockedBy);

/// <summary>
/// The answer to <see cref="CellStorageClient.RefreshAsync"/>.
/// </summary>
/// <param name="ErrorCode">The server's ErrorCode; null when the client sent nothing, its lock having lapsed.</param>
public sealed record RefreshResult(RefreshOutcome Outcome, CoauthStatus CoauthStatus, string? ErrorCode = null, string? ErrorMessage = null);

/// <summary>
/// The answer to <see cref="CellStorageClient.SaveAsync"/>.
/// </summary>
/// <param name="ErrorCode">The server's ErrorCode (<c>CellRequestFail</c> for an error in the FSSHTTPB answer, which
/// <paramref name="ErrorMessage"/> then describes); null when saved, or when the client put nothing: its lock having
/// lapsed, or the file having changed on the server.</param>
public sealed record SaveResult(SaveOutcome Outcome, string? ErrorCode = null, string? ErrorMessage = null);

/// <summary>
/// The type of a lock of the cell storage service ([MS-FSSHTTP] 2.2.5.9, LockTypes).
/// </summary>
public enum CellLockType
{
    None,

    /// <summary>
    /// The shared lock of a coauthoring session.
    /// </summary>
    SchemaLock,

    ExclusiveLock
}

/// <summary>
/// The status of a coauthoring session ([MS-FSSHTTP] 2.2.5.3, CoauthStatusType).
/// </summary>
public enum CoauthStatus
{
    /// <summary>
    /// A value the server sent that is none of the others, or none.
    /// </summary>
    Unknown,

    /// <summary>
    /// No one is in the session. SharePoint Server 2016 answers <see cref="Alone"/> instead.
    /// </summary>
    None,

    /// <summary>
    /// The client is the only one in the session (SharePoint Server 2016: or no one is).
    /// </summary>
    Alone,

    /// <summary>
    /// Others are in the session too.
    /// </summary>
    Coauthoring
}

public enum RefreshOutcome
{
    /// <summary>
    /// The lock is refreshed for the timeout of the join.
    /// </summary>
    Refreshed,

    /// <summary>
    /// The client no longer holds the lock: it has not joined, it exited, the timeout of its join passed since its
    /// last join or refresh, the server answered that another lock holds the document, or it answered <c>Success</c>
    /// naming no lock (the ErrorCode is then <c>Success</c>). Nothing was refreshed: join again.
    /// </summary>
    Lapsed,

    /// <summary>
    /// The server refused the refresh for another reason, given by the ErrorCode.
    /// </summary>
    Failed
}

public enum SaveOutcome
{
    Saved,

    /// <summary>
    /// The document changed on the server since the client opened or last saved it: another client saved first, or the
    /// server changed the file. Found by the client's query before the put, with no ErrorCode, or refused by the server
    /// (the Cell error CoherencyFailure, 12, of [MS-FSSHTTPB] 2.2.3.2.1). Nothing was saved, nor will be until
    /// <see cref="CellStorageClient.OpenAsync"/> reads the server's file.
    /// </summary>
    CoherencyFailure,

    /// <summary>
    /// The client does not hold the lock, as for <see cref="RefreshOutcome.Lapsed"/>, or the server refused the lock of
    /// the save. Nothing was saved.
    /// </summary>
    Lapsed,

    /// <summary>
    /// The server refused the save for another reason, given by the ErrorCode and the ErrorMessage.
    /// </summary>
    Failed
}

/// <summary>
/// A request as plain values, for a browser to send with <c>fetch</c> and <c>keepalive</c> as the page goes away: the
/// URL to POST to, the body, and the headers (<c>Content-Type</c> and <c>SOAPAction</c>).
/// </summary>
public sealed record CellStorageRequest(string Url, string Body, IReadOnlyDictionary<string, string> Headers);

/// <summary>
/// The cell storage service did not answer as one: an HTTP error, a body that is not a SOAP answer (SharePoint
/// redirects to its error page for a request it cannot read), or a sub-request that failed where the operation has no
/// result to give it in, as an open.
/// </summary>
public sealed class CellStorageException(string message, HttpStatusCode? statusCode = null, string? errorCode = null, Exception? inner = null) :
    Exception(message, inner)
{
    /// <summary>
    /// The HTTP status of the answer, when it was not a success.
    /// </summary>
    public HttpStatusCode? StatusCode { get; } = statusCode;

    /// <summary>
    /// The ErrorCode of the sub-request that failed, when one did.
    /// </summary>
    public string? ErrorCode { get; } = errorCode;
}
