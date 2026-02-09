using EmailArchiveApp.Core.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace EmailArchiveApp.Core.Services
{
    /// <summary>
    /// Centralized retry logic for archive operations with exponential backoff.
    /// Handles automatic retry for both single-stage and multi-stage operations.
    /// </summary>
    public class RetryLogicService
    {
        private const int MAX_RETRY_ATTEMPTS = 3;
        private const int BASE_DELAY_MS = 1000; // 1 second

        /// <summary>
        /// Retry model for tracking failed operations.
        /// </summary>
        public class RetryItem<T>
        {
            public T Item { get; set; }
            public int Attempt { get; set; }
            public string LastError { get; set; }
            public DateTime LastAttemptTime { get; set; }
        }

        /// <summary>
        /// Execute operation with automatic retry logic.
        /// Retries up to MAX_RETRY_ATTEMPTS times with exponential backoff.
        /// </summary>
        /// <typeparam name="T">Type of item being processed</typeparam>
        /// <param name="item">The item to process</param>
        /// <param name="operation">The operation to execute</param>
        /// <param name="onRetry">Optional callback for retry notifications</param>
        /// <param name="cancellationToken">Cancellation token</param>
        /// <returns>True if operation succeeded, false if all attempts failed</returns>
        public async Task<bool> ExecuteWithRetryAsync<T>(
            T item,
            Func<T, Task<bool>> operation,
            Action<T, int, string> onRetry = null,
            CancellationToken cancellationToken = default)
        {
            for (int attempt = 1; attempt <= MAX_RETRY_ATTEMPTS; attempt++)
            {
                try
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    bool success = await operation(item);

                    if (success)
                    {
                        if (attempt > 1)
                        {
                            AppLogger.Info($"Operation succeeded on attempt {attempt}/{MAX_RETRY_ATTEMPTS}");
                        }
                        return true;
                    }

                    // Operation returned false - retry
                    if (attempt < MAX_RETRY_ATTEMPTS)
                    {
                        await DelayWithBackoff(attempt, cancellationToken);
                        onRetry?.Invoke(item, attempt, "Operation returned false");
                    }
                }
                catch (OperationCanceledException)
                {
                    throw; // Don't retry cancelled operations
                }
                catch (Exception ex)
                {
                    AppLogger.Warn($"Attempt {attempt}/{MAX_RETRY_ATTEMPTS} failed: {ex.Message}");

                    if (attempt < MAX_RETRY_ATTEMPTS)
                    {
                        await DelayWithBackoff(attempt, cancellationToken);
                        onRetry?.Invoke(item, attempt, ex.Message);
                    }
                    else
                    {
                        AppLogger.Error($"All {MAX_RETRY_ATTEMPTS} attempts failed for operation", ex);
                        return false;
                    }
                }
            }

            return false;
        }

        /// <summary>
        /// Process batch of items with retry logic.
        /// Returns lists of successful and failed items.
        /// </summary>
        public async Task<(List<T> succeeded, List<RetryItem<T>> failed)> ProcessBatchWithRetryAsync<T>(
            List<T> items,
            Func<T, Task<bool>> operation,
            Action<T, int, int, string> progressCallback = null,
            CancellationToken cancellationToken = default)
        {
            var succeeded = new List<T>();
            var failedItems = new Dictionary<T, RetryItem<T>>();

            // Initial attempt for all items
            foreach (var item in items)
            {
                cancellationToken.ThrowIfCancellationRequested();

                bool success = await ExecuteWithRetryAsync(
                    item,
                    operation,
                    (itm, attempt, error) =>
                    {
                        progressCallback?.Invoke(itm, attempt, MAX_RETRY_ATTEMPTS, error);
                    },
                    cancellationToken
                );

                if (success)
                {
                    succeeded.Add(item);
                }
                else
                {
                    failedItems[item] = new RetryItem<T>
                    {
                        Item = item,
                        Attempt = MAX_RETRY_ATTEMPTS,
                        LastAttemptTime = DateTime.UtcNow
                    };
                }
            }

            AppLogger.Info($"Batch complete: {succeeded.Count} succeeded, {failedItems.Count} failed after {MAX_RETRY_ATTEMPTS} attempts");

            return (succeeded, failedItems.Values.ToList());
        }

        /// <summary>
        /// Multi-stage retry for operations with multiple steps (export → upload → verify).
        /// Retries from the beginning on any stage failure.
        /// </summary>
        /// <typeparam name="T">Type of item being processed</typeparam>
        /// <param name="item">The item to process</param>
        /// <param name="stages">List of stages to execute sequentially</param>
        /// <param name="onStageRetry">Optional callback for stage retry notifications</param>
        /// <param name="cancellationToken">Cancellation token</param>
        /// <returns>True if all stages succeeded, false otherwise</returns>
        public async Task<bool> ExecuteMultiStageWithRetryAsync<T>(
            T item,
            List<Func<T, Task<(bool success, string stageName)>>> stages,
            Action<T, string, int, string> onStageRetry = null,
            CancellationToken cancellationToken = default)
        {
            for (int attempt = 1; attempt <= MAX_RETRY_ATTEMPTS; attempt++)
            {
                try
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    // Execute all stages sequentially
                    bool allStagesSucceeded = true;
                    string failedStage = null;

                    for (int stageIndex = 0; stageIndex < stages.Count; stageIndex++)
                    {
                        var stage = stages[stageIndex];
                        var (success, stageName) = await stage(item);

                        if (!success)
                        {
                            allStagesSucceeded = false;
                            failedStage = stageName;

                            AppLogger.Warn($"Stage '{stageName}' failed on attempt {attempt}/{MAX_RETRY_ATTEMPTS}");

                            if (attempt < MAX_RETRY_ATTEMPTS)
                            {
                                onStageRetry?.Invoke(item, stageName, attempt, $"Stage {stageName} failed");
                                await DelayWithBackoff(attempt, cancellationToken);
                            }

                            break; // Stop processing further stages
                        }
                    }

                    if (allStagesSucceeded)
                    {
                        if (attempt > 1)
                        {
                            AppLogger.Info($"Multi-stage operation succeeded on attempt {attempt}/{MAX_RETRY_ATTEMPTS}");
                        }
                        return true;
                    }

                    // If we've exhausted retries, fail
                    if (attempt >= MAX_RETRY_ATTEMPTS)
                    {
                        AppLogger.Error($"All {MAX_RETRY_ATTEMPTS} attempts failed. Last failed stage: {failedStage}");
                        return false;
                    }
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    AppLogger.Error($"Multi-stage attempt {attempt}/{MAX_RETRY_ATTEMPTS} failed with exception: {ex.Message}", ex);

                    if (attempt < MAX_RETRY_ATTEMPTS)
                    {
                        onStageRetry?.Invoke(item, "Exception", attempt, ex.Message);
                        await DelayWithBackoff(attempt, cancellationToken);
                    }
                    else
                    {
                        return false;
                    }
                }
            }

            return false;
        }

        /// <summary>
        /// Exponential backoff delay.
        /// Attempt 1: 1 second
        /// Attempt 2: 2 seconds
        /// Attempt 3: 4 seconds
        /// </summary>
        private async Task DelayWithBackoff(int attempt, CancellationToken cancellationToken)
        {
            int delayMs = BASE_DELAY_MS * (int)Math.Pow(2, attempt - 1);
            AppLogger.Debug($"Waiting {delayMs}ms before retry attempt {attempt + 1}");
            await Task.Delay(delayMs, cancellationToken);
        }

        /// <summary>
        /// Cleanup helper for partial local files.
        /// </summary>
        public async Task CleanupPartialFileAsync(string filePath, Action<string> logAction = null)
        {
            try
            {
                if (System.IO.File.Exists(filePath))
                {
                    await Task.Run(() => System.IO.File.Delete(filePath));
                    logAction?.Invoke($"Cleaned up partial file: {filePath}");
                    AppLogger.Debug($"Deleted partial file: {filePath}");
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"Failed to cleanup partial file '{filePath}': {ex.Message}");
            }
        }

        /// <summary>
        /// Cleanup helper for cloud storage (OneDrive/Google).
        /// </summary>
        public async Task<bool> CleanupCloudFileAsync(
            string fileId,
            Func<string, Task<bool>> deleteOperation,
            Action<string> logAction = null)
        {
            try
            {
                if (!string.IsNullOrEmpty(fileId))
                {
                    bool deleted = await deleteOperation(fileId);
                    if (deleted)
                    {
                        logAction?.Invoke($"Cleaned up partial cloud file: {fileId}");
                        AppLogger.Debug($"Deleted partial cloud file: {fileId}");
                        return true;
                    }
                }
            }
            catch (Exception ex)
            {
                AppLogger.Warn($"Failed to cleanup cloud file '{fileId}': {ex.Message}");
            }
            return false;
        }
    }
}