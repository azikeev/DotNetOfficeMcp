using System.Collections.Concurrent;

namespace OfficeDotNetMCP.Infrastructure.Com;

/// <summary>
/// Dedicated STA thread for all Office COM Interop calls. COM objects created on this
/// thread must only be used through <see cref="InvokeAsync{T}"/> / <see cref="Invoke{T}"/>;
/// calling them from arbitrary ThreadPool threads leads to RPC_E_* failures.
/// </summary>
public sealed class ComDispatcher : IDisposable
{
    private readonly BlockingCollection<WorkItem> _queue = new();
    private readonly Thread _thread;
    private readonly TimeSpan _joinTimeout;
    private readonly object _gate = new();
    private bool _stopped;

    public ComDispatcher() : this(TimeSpan.FromSeconds(10))
    {
    }

    internal ComDispatcher(TimeSpan joinTimeout)
    {
        _joinTimeout = joinTimeout;
        _thread = new Thread(ProcessQueue)
        {
            IsBackground = true,
            Name = "OfficeComStaDispatcher",
        };
        _thread.SetApartmentState(ApartmentState.STA);
        _thread.Start();
    }

    public bool IsOnDispatcherThread => Thread.CurrentThread == _thread;

    public Task InvokeAsync(Action action, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(action);
        return InvokeAsync<object?>(() => { action(); return null; }, cancellationToken);
    }

    public Task<T> InvokeAsync<T>(Func<T> func, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(func);
        cancellationToken.ThrowIfCancellationRequested();

        // Inline execution when already on the STA thread avoids a self-deadlock.
        if (IsOnDispatcherThread)
        {
            try
            {
                return Task.FromResult(func());
            }
            catch (OperationCanceledException)
            {
                return Task.FromCanceled<T>(new CancellationToken(canceled: true));
            }
            catch (Exception ex)
            {
                return Task.FromException<T>(ex);
            }
        }

        var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        var item = new WorkItem(() =>
        {
            try
            {
                tcs.TrySetResult(func());
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }
        });

        if (cancellationToken.CanBeCanceled)
        {
            item.CancellationRegistration = cancellationToken.Register(() =>
            {
                // Cancellation wins only before the STA thread starts the item; once running,
                // the caller gets the real result/exception — a COM call cannot be aborted.
                if (item.TryCancel())
                {
                    tcs.TrySetCanceled(cancellationToken);
                }
            });
        }

        lock (_gate)
        {
            if (_stopped)
            {
                item.CancellationRegistration.Dispose();
                throw new ObjectDisposedException(nameof(ComDispatcher));
            }

            try
            {
                _queue.Add(item);
            }
            catch (InvalidOperationException)
            {
                item.CancellationRegistration.Dispose();
                throw new ObjectDisposedException(nameof(ComDispatcher));
            }
        }

        return tcs.Task;
    }

    public void Invoke(Action action, CancellationToken cancellationToken = default) =>
        InvokeAsync(action, cancellationToken).GetAwaiter().GetResult();

    public T Invoke<T>(Func<T> func, CancellationToken cancellationToken = default) =>
        InvokeAsync(func, cancellationToken).GetAwaiter().GetResult();

    private void ProcessQueue()
    {
        IOleMessageFilter? previous = null;
        try
        {
            // R19-T01: the filter must be registered on the STA thread itself; it turns
            // "server busy" into a bounded retry instead of an infinite COM wait.
            previous = ComMessageFilterRegistration.Register(new ComMessageFilter());
            foreach (var item in _queue.GetConsumingEnumerable())
            {
                try
                {
                    if (item.TryStart())
                    {
                        item.Execute();
                    }
                }
                finally
                {
                    item.CancellationRegistration.Dispose();
                }
            }
        }
        finally
        {
            ComMessageFilterRegistration.Restore(previous);
            // The consumer owns the queue: it is the only thread that drains it, and shutdown
            // is published under _gate before CompleteAdding, so no Add can race this Dispose.
            _queue.Dispose();
        }
    }

    public void Dispose()
    {
        lock (_gate)
        {
            if (_stopped)
            {
                return;
            }

            _stopped = true;
            try
            {
                _queue.CompleteAdding();
            }
            catch (ObjectDisposedException)
            {
                // CompleteAdding publishes completion and then re-checks disposal; the consumer
                // can drain and dispose the queue inside that window. The shutdown already
                // happened — treat it as success (R18 §7.4).
            }
        }

        if (!IsOnDispatcherThread)
        {
            _thread.Join(_joinTimeout);
        }
    }

    private sealed class WorkItem(Action execute)
    {
        private const int Pending = 0;
        private const int Running = 1;
        private const int CancelledState = 2;

        private int _state = Pending;

        public Action Execute { get; } = execute;
        public CancellationTokenRegistration CancellationRegistration;

        public bool TryStart() => Interlocked.CompareExchange(ref _state, Running, Pending) == Pending;
        public bool TryCancel() => Interlocked.CompareExchange(ref _state, CancelledState, Pending) == Pending;
    }
}
