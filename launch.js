/*
 * Puts one saved address in the Bcc line of an email when somebody outside the
 * sender's own company is on it. It never sends, blocks or changes anything else.
 *
 * Classic Outlook for Windows runs this file on its own, without a web page, and
 * older versions of it only read ES2016. So: one file, no imports, no
 * async/await, no conditional operator, no reliance on Office.onReady.
 *
 * What is remembered about an email:
 *   sessionData       while it is open:  "new", "adding:...", "added", "removed"
 *   customProperties  with the draft:    a mark that the address has been in it. If it is
 *                                        missing when the draft is opened again, the
 *                                        person deleted it
 */
(function () {
  "use strict";

  var STATE_KEY = "bccState";
  var MARK_KEY = "bccAdded";

  var FRESH = "new";
  var ADDED = "added";
  var REMOVED = "removed";
  var CLAIM = "adding:";

  // One ordinary address, with nothing Outlook could stumble over. The same line is in pane.js.
  var ADDRESS = /^[\w%+&'=~-]+(\.[\w%+&'=~-]+)*@([a-z0-9]([a-z0-9-]*[a-z0-9])?\.)+[a-z]{2,}$/i;

  var GIVE_UP_MS = 25000;    // work on one event stops by then, whatever happens
  var HOLD_MS = 45000;       // a finished event waits at most this long for the ones behind it (the phone allows 60 s)
  var CLAIM_MS = 30000;      // a claim older than this was left by a handler that was stopped
  var LOOK_AGAIN_MS = 1500;  // a reply may get its recipients a moment after it opens
  var SETTLE_MS = 500;       // time for a second handler to show that it wants to add it too

  var waiting = [];
  var finished = [];
  var holdTimer = null;
  var busy = false;

  /* ---- events, handled one at a time ---- */

  function onNewEmail(event) {
    enqueue(event, true);
  }

  function onRecipientsChanged(event) {
    enqueue(event, false);
  }

  function enqueue(event, isNew) {
    var job = { event: event, isNew: isNew, item: null, over: false, timer: null, since: Date.now() };
    try {
      job.item = Office.context.mailbox.item;
    } catch (e) {
      job.item = null;
    }
    waiting.push(job);
    next();
  }

  function next() {
    if (busy || waiting.length === 0) {
      return;
    }
    busy = true;
    var job = waiting.shift();
    if (typeof setTimeout === "function") {
      job.timer = setTimeout(function () { finish(job); }, GIVE_UP_MS);
    }
    step(job, function () { run(job); })();
  }

  function finish(job) {
    if (job.over) {
      return;
    }
    job.over = true;
    if (job.timer !== null && typeof clearTimeout === "function") {
      clearTimeout(job.timer);
    }
    busy = false;
    finished.push(job.event);
    if (waiting.length === 0) {
      completeAll();
      return;
    }
    if (holdTimer === null && typeof setTimeout === "function") {
      holdTimer = setTimeout(completeAll, Math.max(0, HOLD_MS - (Date.now() - job.since)));
    }
    next();
  }

  // The only place that calls event.completed, and only once for each event. Outlook may end
  // this script at that call, so it waits until no other event is being handled.
  function completeAll() {
    if (holdTimer !== null) {
      clearTimeout(holdTimer);
      holdTimer = null;
    }
    finished.splice(0).forEach(function (event) {
      try {
        event.completed();
      } catch (e) {
        // Outlook has already closed this event.
      }
    });
  }

  // Wraps every callback: it runs once, not after the job is over, and an error ends the job.
  function step(job, fn) {
    var used = false;
    return function (result) {
      if (used || job.over) {
        return;
      }
      used = true;
      try {
        fn(result);
      } catch (e) {
        finish(job);
      }
    };
  }

  function succeeded(result) {
    return Boolean(result) && result.status === Office.AsyncResultStatus.Succeeded;
  }

  /* ---- the decision ---- */

  function run(job) {
    var settings = Office.context.roamingSettings;
    job.address = clean(settings.get("address"));
    job.everyone = settings.get("everyone") === true;
    job.own = domainOf(clean(Office.context.mailbox.userProfile.emailAddress));

    if (!isAddress(job.address) || !isEmail(job.item) || (!job.own && !job.everyone)) {
      finish(job);
      return;
    }

    job.hasSession = hasSession(job.item);
    if (job.hasSession) {
      start(job);
    } else if (job.isNew) {
      // Outlook with only the first event: it fires once per email, so nothing to remember.
      look(job, "");
    } else {
      finish(job);
    }
  }

  function start(job) {
    readState(job, function (state) {
      if (state === REMOVED) {
        finish(job);
      } else if (isRecentClaim(state)) {
        checkAdded(job);
      } else if (state === ADDED && !bccMayHaveChanged(job)) {
        finish(job);
      } else {
        look(job, state);
      }
    });
  }

  // Another handler is adding the address, or was stopped before it could note that it did.
  function checkAdded(job) {
    readField(job, job.item.bcc, function (bcc) {
      if (contains(bcc, job.address)) {
        remember(job, ADDED);
      } else {
        finish(job);
      }
    });
  }

  function look(job, state) {
    readPeople(job, function (people) {
      if (contains(people, job.address)) {
        remember(job, ADDED);
        return;
      }
      if (state === ADDED) {
        // It was there and now it is not: the person deleted it.
        remember(job, REMOVED);
        return;
      }
      if (!anyCounts(job, people)) {
        nobodyYet(job, state, people);
        return;
      }
      if (job.isNew || state === FRESH) {
        addOnce(job);
        return;
      }
      // An email that was not seen being started, such as a draft opened again.
      loadMark(job, function (marks) {
        if (isMarked(marks)) {
          note(job, REMOVED);
        } else {
          addOnce(job);
        }
      });
    });
  }

  function nobodyYet(job, state, people) {
    if (!job.isNew || state !== "") {
      finish(job);
      return;
    }
    if (people.length === 0 && !job.lookedAgain && isBrowser()) {
      job.lookedAgain = true;
      pause(job, LOOK_AGAIN_MS, function () { again(job); });
      return;
    }
    if (!job.hasSession) {
      finish(job);
      return;
    }
    // The second event may have added the address in the meantime: do not write over its note.
    readState(job, function (now) {
      if (now === "") {
        // A forward can inherit the mark of the email it was made from.
        writeState(job, FRESH, function () { setMark(job, false); });
      } else {
        finish(job);
      }
    });
  }

  function again(job) {
    if (job.hasSession) {
      start(job);
    } else {
      look(job, "");
    }
  }

  /* ---- adding it, once ---- */

  function addOnce(job) {
    isMeeting(job, function (meeting) {
      if (meeting) {
        finish(job);
      } else if (job.hasSession) {
        claim(job);
      } else {
        add(job);
      }
    });
  }

  // Two events can run side by side in two separate runtimes. Each writes a claim and
  // waits a moment; the one whose claim is still there does the work.
  function claim(job) {
    var mine = CLAIM + Date.now() + ":" + Math.random();
    readState(job, function (before) {
      if (before === ADDED || before === REMOVED || isRecentClaim(before)) {
        finish(job);
        return;
      }
      writeState(job, mine, function (written) {
        if (!written) {
          finish(job);
          return;
        }
        pause(job, SETTLE_MS, function () { checkClaim(job, mine); });
      });
    });
  }

  function checkClaim(job, mine) {
    readState(job, function (now) {
      if (now === FRESH && !job.claimedTwice) {
        // The other event only noted that the email was started.
        job.claimedTwice = true;
        claim(job);
      } else if (now !== mine) {
        finish(job);
      } else {
        addIfStillMissing(job);
      }
    });
  }

  function pause(job, time, then) {
    if (typeof setTimeout === "function") {
      setTimeout(step(job, then), time);
    } else {
      then();
    }
  }

  function addIfStillMissing(job) {
    job.item.bcc.getAsync(step(job, function (result) {
      if (!succeeded(result)) {
        note(job, FRESH);
      } else if (contains(result.value, job.address)) {
        remember(job, ADDED);
      } else {
        add(job);
      }
    }));
  }

  function add(job) {
    var person = { displayName: job.address, emailAddress: job.address };
    try {
      job.item.bcc.addAsync([person], step(job, function (result) {
        if (succeeded(result)) {
          remember(job, ADDED);
        } else {
          note(job, FRESH);
        }
      }));
    } catch (e) {
      note(job, FRESH);
    }
  }

  /* ---- what is remembered about this email ---- */

  function hasSession(item) {
    var data = item.sessionData;
    return Boolean(data) && typeof data.getAllAsync === "function" && typeof data.setAsync === "function";
  }

  function readState(job, then) {
    job.item.sessionData.getAllAsync(step(job, function (result) {
      var all;
      if (!succeeded(result)) {
        if (job.isNew) {
          then("");
        } else {
          finish(job);
        }
        return;
      }
      all = result.value;
      if (typeof all === "string" && all !== "") {
        all = JSON.parse(all);
      }
      if (all && typeof all[STATE_KEY] === "string") {
        then(all[STATE_KEY]);
      } else {
        then("");
      }
    }));
  }

  function writeState(job, value, then) {
    job.item.sessionData.setAsync(STATE_KEY, value, step(job, function (result) {
      then(succeeded(result));
    }));
  }

  function note(job, value) {
    if (!job.hasSession) {
      finish(job);
      return;
    }
    writeState(job, value, function () { finish(job); });
  }

  function isRecentClaim(state) {
    var age;
    if (state.indexOf(CLAIM) !== 0) {
      return false;
    }
    age = Date.now() - parseInt(state.slice(CLAIM.length), 10);
    return age >= 0 && age < CLAIM_MS;
  }

  // For ADDED and REMOVED: also marks the draft, for when it is opened again.
  function remember(job, value) {
    if (!job.hasSession) {
      finish(job);
      return;
    }
    writeState(job, value, function () { setMark(job, true); });
  }

  function setMark(job, wanted) {
    loadMark(job, function (marks) {
      if (!marks || isMarked(marks) === wanted) {
        finish(job);
        return;
      }
      marks.set(MARK_KEY, String(wanted));
      marks.saveAsync(step(job, function () { finish(job); }));
    });
  }

  function loadMark(job, then) {
    if (typeof job.item.loadCustomPropertiesAsync !== "function") {
      then(null);
      return;
    }
    job.item.loadCustomPropertiesAsync(step(job, function (result) {
      if (succeeded(result)) {
        then(result.value);
      } else {
        finish(job);
      }
    }));
  }

  function isMarked(marks) {
    return Boolean(marks) && String(marks.get(MARK_KEY)) === "true";
  }

  /* ---- reading the email ---- */

  function isEmail(item) {
    if (!item || String(item.itemType || "message").toLowerCase() !== "message") {
      return false;
    }
    return [item.to, item.cc, item.bcc].every(function (field) {
      return Boolean(field) && typeof field.getAsync === "function";
    }) && typeof item.bcc.addAsync === "function";
  }

  // Forwarding or answering an invitation can open as a message. Leave those alone.
  function isMeeting(job, then) {
    var canAsk = false;
    try {
      canAsk = typeof job.item.getItemClassAsync === "function" &&
        Office.context.requirements.isSetSupported("Mailbox", "1.14");
    } catch (e) {
      canAsk = false;
    }
    if (!canAsk) {
      then(false);
      return;
    }
    job.item.getItemClassAsync(step(job, function (result) {
      then(succeeded(result) && String(result.value).toLowerCase().indexOf("ipm.schedule") === 0);
    }));
  }

  function readPeople(job, then) {
    readField(job, job.item.to, function (to) {
      readField(job, job.item.cc, function (cc) {
        readField(job, job.item.bcc, function (bcc) {
          then(to.concat(cc, bcc));
        });
      });
    });
  }

  function readField(job, field, then) {
    field.getAsync(step(job, function (result) {
      if (succeeded(result)) {
        then(result.value || []);
      } else {
        finish(job);
      }
    }));
  }

  // Classic Outlook has no document. It needs no second look: it raises the second event
  // when recipients come later.
  function isBrowser() {
    return typeof document !== "undefined";
  }

  function bccMayHaveChanged(job) {
    var fields = job.event.changedRecipientFields;
    return !fields || fields.bcc === true;
  }

  /* ---- addresses ---- */

  function addressOf(person) {
    if (typeof person === "string") {
      return clean(person);
    }
    if (!person) {
      return "";
    }
    return clean(person.emailAddress) || clean(person.displayName);
  }

  function contains(people, address) {
    return (people || []).some(function (person) { return addressOf(person) === address; });
  }

  // Does somebody here call for the address: a person outside, or anybody when the box is ticked.
  function anyCounts(job, people) {
    return people.some(function (person) {
      var address = addressOf(person);
      if (address === "" || address === job.address) {
        return false;
      }
      return job.everyone || isOutside(address, job.own);
    });
  }

  function isOutside(address, own) {
    var domain = domainOf(address);
    var tail = "." + own;
    if (domain === "" || own === "" || domain === own) {
      return false;
    }
    return domain.slice(-tail.length) !== tail;
  }

  function clean(text) {
    var value;
    var inside;
    if (typeof text !== "string") {
      return "";
    }
    value = text.trim().toLowerCase();
    inside = /<([^<>]*)>$/.exec(value);
    if (inside) {
      value = inside[1].trim();
    }
    return value.replace(/^(smtp|mailto):/, "").replace(/^['"]+|['"]+$/g, "").trim();
  }

  // Empty for anything that is not a normal internet address, such as Exchange's
  // internal "/o=.../cn=..." names and the "imceaex-" form of them: those are colleagues.
  function domainOf(address) {
    var at = address.lastIndexOf("@");
    var domain;
    if (at < 1 || address.charAt(0) === "/" || address.indexOf("imceaex-") === 0) {
      return "";
    }
    domain = address.slice(at + 1).replace(/\.+$/, "");
    if (/^[^\s@,;:<>()"'\/\\]+\.[^\s@,;:<>()"'\/\\.]+$/.test(domain)) {
      return domain;
    }
    return "";
  }

  function isAddress(address) {
    return address.length < 255 && ADDRESS.test(address);
  }

  /* ---- names used in the manifest ---- */

  Office.actions.associate("onNewEmail", onNewEmail);
  Office.actions.associate("onRecipientsChanged", onRecipientsChanged);
}());
