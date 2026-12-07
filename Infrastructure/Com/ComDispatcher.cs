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

    public ComDispatcher()
    {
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
                item.Cancelled = true;
                tcs.TrySetCanceled(cancellationToken);
            });
        }

        try
        {
            _queue.Add(item);
        }
        catch (InvalidOperationException)
        {
            throw new ObjectDisposedException(nameof(ComDispatcher));
        }

        return tcs.Task;
    }

    public void Invoke(Action action, CancellationToken cancellationToken = default) =>
        InvokeAsync(action, cancellationToken).GetAwaiter().GetResult();

    public T Invoke<T>(Func<T> func, CancellationToken cancellationToken = default) =>
        InvokeAsync(func, cancellationToken).GetAwaiter().GetResult();

    private void ProcessQueue()
    {
        foreach (var item in _queue.GetConsumingEnumerable())
        {
            try
            {
                if (!item.Cancelled)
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

    public void Dispose()
    {
        _queue.CompleteAdding();
        if (!IsOnDispatcherThread)
        {
            _thread.Join(TimeSpan.FromSeconds(10));
        }
        _queue.Dispose();
    }

    private sealed class WorkItem(Action execute)
    {
        public Action Execute { get; } = execute;
        public volatile bool Cancelled;
        public CancellationTokenRegistration CancellationRegistration;
    }
}
