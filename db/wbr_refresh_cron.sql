-- Make the deck rebuild on its own, from the database side.
--
-- The deck workflow (.github/workflows/wbr.yml) also carries its own cron, but
-- GitHub's scheduler delays or drops schedule events under load: on 17 Dec 2026
-- the 21:37Z fire had not happened 17 minutes later. This job is the reliable
-- trigger. It calls the same function the presentation tab's Refresh button
-- calls, so both paths start exactly the same rebuild.
--
-- Applied once to the kfg-ops project; re-running it is safe (cron.schedule
-- replaces the job with the same name).

select cron.schedule('kfg-wbr-refresh', '*/30 * * * *',
  $job$ select net.http_post(
      url := 'https://lwoysbznsqjebkwpwjvb.supabase.co/functions/v1/kfg-refresh-wbr',
      headers := jsonb_build_object('Content-Type','application/json'),
      body := '{}'::jsonb, timeout_milliseconds := 25000) $job$);
