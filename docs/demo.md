# Local demo

Install the project's dependencies first, then run `npm run demo` to start the local demo at http://127.0.0.1:8791/.
Leave that terminal running and open the address in your browser.
In another terminal, run `npm run health` to check both fake accounts.
The 21 checks cover the page, account state, tool list and nine reads per provider. Failures give a non-zero exit.
Stop the demo with Ctrl-C.
Demo state is kept separately under `.wrangler/demo`.
The demo uses local fakes and refuses configured real client IDs. Event subscriptions and webhooks are disabled.
Startup waits for the fake provider and the local worker. Health checks have request deadlines and response size limits.
