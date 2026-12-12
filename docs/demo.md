# Local demo

Install the project's dependencies first.
Run `npm run demo` to start the local demo at http://127.0.0.1:8791/.
Leave that terminal running and open the address in your browser.
In another terminal, run `npm run health` to check both fake accounts.
Each line shows a pass or failure and elapsed time; failures give a non-zero exit.
Stop the demo with Ctrl-C.
Demo state is kept separately under `.wrangler/demo`.
The demo uses the test provider fakes and refuses configured real client IDs.
The demo is local only and does not sign in to real accounts.
