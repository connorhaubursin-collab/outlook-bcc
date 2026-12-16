/* The small settings pane: one address, one checkbox, kept in the mailbox (roamingSettings). */
(function () {
  "use strict";

  // One ordinary address, with nothing Outlook could stumble over. The same line is in launch.js.
  var ADDRESS = /^[\w%+&'=~-]+(\.[\w%+&'=~-]+)*@([a-z0-9]([a-z0-9-]*[a-z0-9])?\.)+[a-z]{2,}$/i;
  // Signs nobody can see that come along when an address is pasted.
  var INVISIBLE = /[\u00AD\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g;
  var SAVE_LIMIT_MS = 15000;

  var address = document.getElementById("address");
  var everyone = document.getElementById("everyone");
  var save = document.getElementById("save");
  var status = document.getElementById("status");
  var message = document.getElementById("message");
  var settings = null;
  var saves = 0;

  function say(text, isProblem) {
    message.textContent = text;
    message.className = isProblem ? "problem" : "";
  }

  function enable(on) {
    address.disabled = !on;
    everyone.disabled = !on;
    save.disabled = !on;
  }

  function saved() {
    return { address: String(settings.get("address") || ""), everyone: settings.get("everyone") === true };
  }

  function showStatus() {
    if (!saved().address) {
      status.textContent = "Off: no address saved";
    } else if (isTooOld()) {
      status.textContent = "Saved, but not working in this Outlook";
    } else {
      status.textContent = "On";
    }
  }

  function sayTooOld() {
    say("This version of Outlook is too old to add the address by itself.", true);
  }

  function put(values) {
    settings.set("address", values.address);
    settings.set("everyone", values.everyone);
  }

  // Classic Outlook before version 2110 can show this pane but cannot add the address by itself.
  function isTooOld() {
    try {
      return Office.context.platform === Office.PlatformType.PC &&
        !Office.context.requirements.isSetSupported("Mailbox", "1.11");
    } catch (e) {
      return false;
    }
  }

  function onSave(event) {
    var before = saved();
    var now = { address: address.value.replace(INVISIBLE, "").trim(), everyone: everyone.checked };
    var mine;
    var limit;
    event.preventDefault();

    if (now.address && (!ADDRESS.test(now.address) || now.address.length > 254)) {
      say("That is not a full email address.", true);
      address.focus();
      return;
    }

    // An answer that comes after the time limit still counts, unless Save was pressed again.
    function answered(ok) {
      if (mine !== saves) {
        return;
      }
      clearTimeout(limit);
      enable(true);
      if (!ok) {
        say("Not saved. Please try again.", true);
        put(before);
      } else {
        put(now);
        if (isTooOld()) {
          sayTooOld();
        } else if (now.address) {
          say("Saved. It starts with the next email you write. On other devices, or if nothing happens, close Outlook and open it again.");
        } else {
          say("Saved. On other devices, close Outlook and open it again.");
        }
      }
      showStatus();
    }

    saves += 1;
    mine = saves;
    address.value = now.address;
    enable(false);
    say("Saving...");
    limit = setTimeout(function () { answered(false); }, SAVE_LIMIT_MS);
    try {
      put(now);
      settings.saveAsync(function (result) {
        answered(result.status === Office.AsyncResultStatus.Succeeded);
      });
    } catch (e) {
      answered(false);
    }
  }

  if (typeof Office === "undefined") {
    say("Could not load. Close this and open it again.", true);
    return;
  }

  Office.onReady(function (info) {
    if (!info || info.host !== Office.HostType.Outlook) {
      say("Open this from Outlook.");
      return;
    }
    settings = Office.context.roamingSettings;
    address.value = saved().address;
    everyone.checked = saved().everyone;
    document.getElementById("form").addEventListener("submit", onSave);
    enable(true);
    showStatus();
    if (isTooOld()) {
      sayTooOld();
    }
  });
}());
