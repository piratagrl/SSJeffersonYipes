/**
 * SS Jefferson: Yipes! Galactic Travel Simulator
 * 100% Self-Contained Google Apps Script Backend (Google Sheets Database)
 *
 * Setup:
 * 1. Attach this script to a Google Sheet (Extensions -> Apps Script) or set SPREADSHEET_ID below.
 * 2. Add index.html as an HTML file named "index" in the Apps Script project.
 * 3. Add construction.html as an HTML file named "construction" (set SEASON_ENDED = true when the season wraps).
 * 4. Deploy -> New deployment -> Web app.
 */

var SPREADSHEET_ID = ''; // Leave blank when bound to a Google Sheet; otherwise paste Sheet ID.
var SEASON_ENDED = false; // Flip to true and redeploy to display construction.html instead of the game.

var SHEET_NAMES = {
  REVIEWS: 'Reviews',
  TRAVELERS: 'Travelers',
  TAGS: 'TagPresets',
};

function doGet() {
  if (SEASON_ENDED) {
    return HtmlService.createHtmlOutputFromFile('construction')
      .setTitle('Thanks for Participating — Something New Is in the Works!')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  ensureSheets_();
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SS Jefferson: Yipes! Galactic Travel Simulator')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSpreadsheet_() {
  if (SPREADSHEET_ID) {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getCurrentUserKey_() {
  try {
    var email = Session.getActiveUser().getEmail();
    if (email && email.length > 0) {
      return email.toLowerCase();
    }
  } catch (e) {
    // Fallback if domain restricts Session.getActiveUser().getEmail()
  }
  return 'crew-' + Session.getTemporaryActiveUserKey();
}

function ensureSheets_() {
  var ss = getSpreadsheet_();
  if (!ss) throw new Error('No active spreadsheet found. Bind script or set SPREADSHEET_ID.');

  // 1. Reviews tab
  var reviewsSheet = ss.getSheetByName(SHEET_NAMES.REVIEWS);
  if (!reviewsSheet) {
    reviewsSheet = ss.insertSheet(SHEET_NAMES.REVIEWS);
    reviewsSheet.appendRow([
      'review_id',
      'created_at',
      'planet_id',
      'author_name',
      'author_email',
      'rating',
      'tags',
      'review_text',
      'helpful_count',
    ]);
    reviewsSheet.setFrozenRows(1);
    seedInitialReviews_(reviewsSheet);
  }

  // 2. Travelers tab
  var travelersSheet = ss.getSheetByName(SHEET_NAMES.TRAVELERS);
  if (!travelersSheet) {
    travelersSheet = ss.insertSheet(SHEET_NAMES.TRAVELERS);
    travelersSheet.appendRow([
      'traveler_id',
      'display_name',
      'unlocked_souvenirs',
      'reviews_submitted',
      'last_active',
    ]);
    travelersSheet.setFrozenRows(1);
  }

  // 3. TagPresets tab
  var tagsSheet = ss.getSheetByName(SHEET_NAMES.TAGS);
  if (!tagsSheet) {
    tagsSheet = ss.insertSheet(SHEET_NAMES.TAGS);
    tagsSheet.appendRow(['tag_label', 'planet_id', 'active']);
    tagsSheet.setFrozenRows(1);
    var defaults = [
      ['Bait-and-Switch', 'ALL', true],
      ['10/10 Would Crash Again', 'ALL', true],
      ['Needs Better Signage', 'ALL', true],
      ['Coffee Break Approved', 'ALL', true],
    ];
    tagsSheet.getRange(2, 1, defaults.length, 3).setValues(defaults);
  }
}

function seedInitialReviews_(sheet) {
  var seeds = [
    ['seed-lab-1', '2026-12-10T09:15:00.000Z', 'labradotron', 'M. Vance', '', 5, '100% Floof, Goodest Boys', 'Covered in golden fur within 11 seconds of lowering the ramp. My slacks are ruined, my morale is peak. 10/10 belly rubs.', 14],
    ['seed-lab-2', '2026-12-11T14:22:00.000Z', 'labradotron', 'D. Kowalski', '', 4, 'Slobber Hazard, Lost My Boots', 'Docked one star only because the customs officer swallowed my left boot and wagged aggressively when asked for a receipt.', 8],
    ['seed-jam-1', '2026-12-09T11:40:00.000Z', 'jamhandtopia', 'T. Nguyen', '', 2, 'Nonstick Paradox, Left My Shoes Behind', 'The jelly really does slide right off toast! Unfortunately my boots, clipboard, and dignity are now permanent fixtures of Pier 3.', 19],
    ['seed-cof-1', '2026-12-12T08:05:00.000Z', 'coffeedom', 'R. Patel', '', 5, 'Heart Rate 190, Brown Shirt Mandatory', 'Wore a white polo onto the boardwalk like an amateur. Was bumped by four speed-walking locals before noon. Worth every jitter.', 22],
    ['seed-cof-2', '2026-12-13T10:12:00.000Z', 'coffeedom', 'S. Jenkins', '', 4, 'Zero Sleep, Coffee Break Approved', 'Breezed through three weeks of inbox backlog in 14 minutes while staring at the ocean. Have not blinked since Tuesday.', 11],
    ['seed-swa-1', '2026-12-08T16:30:00.000Z', 'swampzenegger', 'K. Okafor', '', 4, 'Skipped Leg Day, Intimidating Frogs', 'A bullfrog with 28-inch biceps helped me parallel park the SS Jefferson using one finger. Kept calling my traps "work-in-progress."', 17],
    ['seed-sgl-1', '2026-12-07T19:00:00.000Z', 'sgleo-bocan', 'A. MacLeod', '', 5, 'Haunted Knitwear, Cozy Boo', 'Bought the softest merino sweater in the galaxy from a translucent gentleman in a tartan kilt. Great shortbread, mild chill in the fitting room.', 15],
    ['seed-det-1', '2026-12-11T12:45:00.000Z', 'detouria-8', 'J. Miller', '', 2, 'Stuck In Roundabout, Good Diner Pancakes', 'Got stuck in a 4-lane roundabout around the World’s Largest Barrel for 4 hours. At least the Exit 4B Diner never closes.', 25],
    ['seed-ama-1', '2026-12-06T15:10:00.000Z', 'amazonia', 'L. Chen', '', 4, 'Scale Issues, Tall Stairs', 'Incredible banquet, though I needed a grappling hook to climb onto my barstool. Souvenir spoon now occupies half the galley.', 9],
    ['seed-veg-1', '2026-12-10T17:20:00.000Z', 'vegetable-prime', 'B. Morales', '', 3, '90-Min Kale Lecture, Zero Predators', 'Broccoli canopy is majestic! Lost 90 minutes politely nodding while a tent-camper explained why celery has feelings.', 13],
    ['seed-col-1', '2026-12-12T13:55:00.000Z', 'colossus-maximus', 'E. Takahashi', '', 1, 'Hamster-Sized Dinos, Bait-and-Switch', 'Drove past 500 terrifying billboards for "Apex Terror Beasts." A 3-inch triceratops sneezed on my sneaker. Demand a refund.', 31],
    ['seed-chl-1', '2026-12-05T18:10:00.000Z', 'chlorophyllia', 'P. Brooks', '', 4, 'Union Break At 5PM, Showbiz Flora', 'Watched a sunflower belt out showtunes until 5:00 PM sharp, then light a clove cigarette and complain about watering schedules.', 16],
    ['seed-spi-1', '2026-12-09T20:05:00.000Z', 'spin-cycle-6', 'N. Kapoor', '', 3, 'Surprise Zero-G, Netted Melons, Velcro Required', 'Cargo-netted melons and industrial chair Velcro should have been my first clue. Lovely picnic right up until 0.0G maintenance floated my iced tea into orbit.', 12],
    ['seed-kod-1', '2026-12-13T07:50:00.000Z', 'kodachroma', 'C. Bennett', '', 5, 'Mandatory Joy, My Cheeks Hurt', 'THIS PLANET IS PERFECT. NOTHING BAD HAPPENED. THE PASTEL BEARS ARE VERY REASONABLE. PLEASE DON’T SEND HELP.', 28],
    ['seed-ear-1', '2026-12-11T21:15:00.000Z', 'earth', 'H. Zhao', '', 2, 'Timeless Solitude?, 40 Tour Buses', 'Thought "Funny Animals" on the postcard was a typo. Spent three hours in Giza gridlock next to a Pizza & Coffee sign—it was not a typo.', 21],
  ];
  sheet.getRange(2, 1, seeds.length, 9).setValues(seeds);
}

function getInitialState() {
  ensureSheets_();
  var ss = getSpreadsheet_();
  var userKey = getCurrentUserKey_();

  // Read Reviews
  var reviewsSheet = ss.getSheetByName(SHEET_NAMES.REVIEWS);
  var revRows = reviewsSheet.getDataRange().getValues();
  var reviews = [];
  for (var i = 1; i < revRows.length; i++) {
    var r = revRows[i];
    if (!r[0]) continue;
    reviews.push({
      id: String(r[0]),
      createdAt: String(r[1]),
      planetId: String(r[2]),
      authorName: String(r[3] || 'Traveler'),
      rating: Number(r[5]) || 5,
      tags: String(r[6] || '')
        .split(',')
        .map(function (t) { return t.trim(); })
        .filter(Boolean),
      text: String(r[7] || ''),
      helpfulCount: Number(r[8]) || 0,
    });
  }
  reviews.sort(function (a, b) {
    return new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime();
  });

  // Read Traveler
  var travelersSheet = ss.getSheetByName(SHEET_NAMES.TRAVELERS);
  var travRows = travelersSheet.getDataRange().getValues();
  var traveler = {
    travelerId: userKey,
    displayName: '',
    unlockedSouvenirs: [],
  };
  for (var j = 1; j < travRows.length; j++) {
    if (String(travRows[j][0]) === userKey) {
      traveler.displayName = String(travRows[j][1] || '');
      traveler.unlockedSouvenirs = String(travRows[j][2] || '')
        .split(',')
        .map(function (s) { return s.trim(); })
        .filter(Boolean);
      break;
    }
  }

  // Read Active TagPresets
  var tagsSheet = ss.getSheetByName(SHEET_NAMES.TAGS);
  var tagRows = tagsSheet.getDataRange().getValues();
  var tagPresets = [];
  for (var k = 1; k < tagRows.length; k++) {
    if (tagRows[k][2] === true || String(tagRows[k][2]).toUpperCase() === 'TRUE') {
      tagPresets.push({
        label: String(tagRows[k][0]),
        planetId: String(tagRows[k][1] || 'ALL'),
      });
    }
  }

  return {
    traveler: traveler,
    reviews: reviews,
    tagPresets: tagPresets,
  };
}

function saveCallsign(displayName) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureSheets_();
    var ss = getSpreadsheet_();
    var sheet = ss.getSheetByName(SHEET_NAMES.TRAVELERS);
    var userKey = getCurrentUserKey_();
    var cleanName = String(displayName || 'Traveler').trim().slice(0, 32) || 'Traveler';
    var now = new Date().toISOString();

    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === userKey) {
        sheet.getRange(i + 1, 2).setValue(cleanName);
        sheet.getRange(i + 1, 5).setValue(now);
        return { ok: true, displayName: cleanName };
      }
    }

    sheet.appendRow([userKey, cleanName, '', 0, now]);
    return { ok: true, displayName: cleanName };
  } finally {
    lock.releaseLock();
  }
}

function submitYipesReview(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureSheets_();
    var ss = getSpreadsheet_();
    var userKey = getCurrentUserKey_();
    var now = new Date().toISOString();
    var reviewId = 'rev-' + new Date().getTime() + '-' + Math.floor(Math.random() * 10000);

    var planetId = String(payload.planetId || '').trim();
    var authorName = String(payload.authorName || 'Traveler').trim().slice(0, 32) || 'Traveler';
    var rating = Math.min(5, Math.max(1, Number(payload.rating) || 5));
    var tags = Array.isArray(payload.tags) ? payload.tags.slice(0, 4).join(', ') : '';
    var text = String(payload.text || '').trim().slice(0, 280);
    if (!planetId || !text) throw new Error('Planet ID and review text are required.');

    var reviewsSheet = ss.getSheetByName(SHEET_NAMES.REVIEWS);
    reviewsSheet.appendRow([
      reviewId,
      now,
      planetId,
      authorName,
      userKey,
      rating,
      tags,
      text,
      0,
    ]);

    // Update Traveler unlocked souvenirs
    var travelersSheet = ss.getSheetByName(SHEET_NAMES.TRAVELERS);
    var travRows = travelersSheet.getDataRange().getValues();
    var unlocked = [];
    var foundRow = -1;

    for (var i = 1; i < travRows.length; i++) {
      if (String(travRows[i][0]) === userKey) {
        foundRow = i + 1;
        unlocked = String(travRows[i][2] || '')
          .split(',')
          .map(function (s) { return s.trim(); })
          .filter(Boolean);
        break;
      }
    }

    if (unlocked.indexOf(planetId) === -1) {
      unlocked.push(planetId);
    }

    if (foundRow > 0) {
      var prevCount = Number(travRows[foundRow - 1][3]) || 0;
      travelersSheet.getRange(foundRow, 2, 1, 4).setValues([
        [authorName, unlocked.join(', '), prevCount + 1, now],
      ]);
    } else {
      travelersSheet.appendRow([userKey, authorName, unlocked.join(', '), 1, now]);
    }

    return {
      review: {
        id: reviewId,
        createdAt: now,
        planetId: planetId,
        authorName: authorName,
        rating: rating,
        tags: tags ? tags.split(',').map(function (t) { return t.trim(); }) : [],
        text: text,
        helpfulCount: 0,
      },
      unlockedSouvenirs: unlocked,
    };
  } finally {
    lock.releaseLock();
  }
}

function upvoteReview(reviewId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = getSpreadsheet_();
    var sheet = ss.getSheetByName(SHEET_NAMES.REVIEWS);
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(reviewId)) {
        var next = (Number(rows[i][8]) || 0) + 1;
        sheet.getRange(i + 1, 9).setValue(next);
        return { ok: true, helpfulCount: next };
      }
    }
    return { ok: false };
  } finally {
    lock.releaseLock();
  }
}
