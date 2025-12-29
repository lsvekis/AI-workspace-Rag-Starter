/**
 * jobs.gs — optional async-ish processing using a Jobs sheet + triggers
 */
const Jobs = (() => {

  function createJob(type, inputObj) {
    const sh = Storage.getJobsSheet_();
    const jobId = 'job_' + Date.now();
    sh.appendRow([jobId, type, 'pending', JSON.stringify(inputObj || {}), '', '', new Date().toISOString(), new Date().toISOString()]);
    return jobId;
  }

  function scheduleWorker(secondsFromNow) {
    ScriptApp.newTrigger('processPendingJobs')
      .timeBased()
      .after((Number(secondsFromNow || 30)) * 1000)
      .create();
  }

  function getJobResult(jobId) {
    const sh = Storage.getJobsSheet_();
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === jobId) {
        return { status: data[i][2], output: data[i][4], error: data[i][5] };
      }
    }
    throw new Error('Job not found: ' + jobId);
  }

  return { createJob, scheduleWorker, getJobResult };
})();

/**
 * Worker entrypoint (must be a global function for triggers).
 * Processes pending jobs in the Jobs sheet.
 */
function processPendingJobs() {
  const sh = Storage.getJobsSheet_();
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const jobId = data[i][0];
    const type = data[i][1];
    const status = data[i][2];
    const inputJson = data[i][3];

    if (status !== 'pending') continue;

    try {
      sh.getRange(i + 1, 3).setValue('running');
      sh.getRange(i + 1, 8).setValue(new Date().toISOString());

      const input = JSON.parse(inputJson || '{}');
      let output = '';

      if (type === 'rag_answer') {
        output = RAG.answerWithRAG(String(input.question || ''));
      } else {
        throw new Error('Unknown job type: ' + type);
      }

      sh.getRange(i + 1, 5).setValue(output);
      sh.getRange(i + 1, 3).setValue('complete');
      sh.getRange(i + 1, 6).setValue('');

    } catch (err) {
      sh.getRange(i + 1, 6).setValue(err.message);
      sh.getRange(i + 1, 3).setValue('failed');
    } finally {
      sh.getRange(i + 1, 8).setValue(new Date().toISOString());
    }
  }
}
