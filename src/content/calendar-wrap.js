const setCalendarWrapEnabled = (() => {
  const timedViewPath = /^\/calendar\/view\/(day|week|workweek)\/?$/i;
  const eventSelector = '.templateColumnContent [role="button"][aria-label]';
  const scrollerSelector = '.inDayScrollContainer[data-is-scrollable="true"]';
  const monthFormatter = new Intl.DateTimeFormat('en', { month: 'long', timeZone: 'UTC' });
  const surfaceSelector = '.ms-Callout, [role="dialog"], [role="alertdialog"]';
  const extensionClass = 'enhanced-outlook-next-day';
  const dateFormatter = new Intl.DateTimeFormat(document.documentElement?.lang || undefined, {
    weekday: 'short', month: 'short', day: 'numeric', timeZone: 'UTC'
  });
  let enabled = false;
  let endHour = 3;
  let openedEvent;
  let frameRequest = 0;
  let mounted;
  let preview;

  const observer = new MutationObserver((changes) => {
    if (!mounted || !mounted.grid.isConnected || changes.some(({ target }) => {
      const element = target.nodeType === Node.ELEMENT_NODE ? target : target.parentElement;
      return element && !element.closest('.' + extensionClass) &&
        (mounted.grid.contains(element) || mounted.axis.contains(element) ||
          element.closest('[data-app-section^="calendar-view-header"], [role="option"], [id="2523"]'));
    })) queue();
  });
  const sizeObserver = new ResizeObserver(queue);

  function queue() {
    if (!enabled || frameRequest) return;
    frameRequest = requestAnimationFrame(() => {
      frameRequest = 0;
      update();
    });
  }

  function nextDate(date) {
    const value = new Date(date);
    value.setUTCDate(value.getUTCDate() + 1);
    return value.toISOString().slice(0, 10);
  }

  function getGrid(doc) {
    const scroller = doc.querySelector(scrollerSelector);
    const timedGroups = scroller?.querySelectorAll('.inDayContentChild');
    if (timedGroups?.length !== 1) return null;
    const grid = timedGroups[0].firstElementChild;
    const axis = scroller.previousElementSibling?.querySelector('div[style*="height:"][style*="width:"]');
    const header = scroller.parentElement.previousElementSibling;
    const dates = [...(header?.querySelectorAll('[data-column-date]') || [])]
      .map((item) => item.getAttribute('data-column-date'));
    const columns = [...(grid?.children || [])].filter((item) => item.style.flexBasis);
    if (!grid?.offsetHeight || !axis?.offsetHeight || !dates.length ||
        dates.some((date) => !/^\d{4}-\d{2}-\d{2}$/.test(date)) ||
        dates.length !== columns.length) return null;
    return { scroller, grid, axis, dates, columns };
  }

  function makeExtension(parent, className) {
    const element = document.createElement('div');
    element.className = extensionClass + ' ' + className;
    parent.append(element);
    return element;
  }

  function unmount() {
    if (!mounted) return;
    sizeObserver.disconnect();
    mounted.body.remove();
    mounted.times.remove();
    mounted = null;
  }

  function stopPreview() {
    if (!preview) return;
    preview.observer.disconnect();
    clearTimeout(preview.timeout);
    preview.frame.remove();
    preview = null;
  }

  function getCalendarSelection(doc) {
    return JSON.stringify([
      [...doc.querySelectorAll('[id="Jump to date selection-region"] [role="option"][aria-selected="true"][title]')]
        .map((option) => option.title).sort(),
      doc.getElementById('2523')?.getAttribute('aria-label')
    ]);
  }

  function moveToDate(doc, request, dates) {
    const first = dates[0];
    const distance = (new Date(request.date) - new Date(first)) / 86400000;
    const direction = distance > 0 ? 'next' : 'previous';
    const menuButton = doc.querySelector('button[aria-label*="Jump to a specific date or date range"]');
    if (Math.abs(distance) < 15 && request.step !== first) {
      const button = doc.querySelector('button[aria-label^="Go to ' + direction + ' week"]');
      if (button) {
        request.step = first;
        button.click();
      }
      return;
    }

    const menu = doc.querySelector('[role="menu"]:has([role="gridcell"])');
    const month = menu?.querySelector('[role="grid"][aria-label]')?.getAttribute('aria-label').split(',')[0];
    if (!month) {
      if (menuButton && request.step !== first) {
        request.step = first;
        menuButton.click();
      }
      return;
    }
    if (request.step === month) return;

    const date = new Date(request.date);
    const targetMonth = monthFormatter.format(date);
    const targetYear = date.getUTCFullYear();
    const dayLabel = date.getUTCDate() + ', ' + targetMonth + ', ' + targetYear;
    const day = menu.querySelector('button[aria-label="' + dayLabel + '"]');
    const displayed = new Date('1 ' + month + ' UTC');
    if (!Number.isFinite(displayed.getTime())) return;
    const yearDistance = targetYear - displayed.getUTCFullYear();
    const monthDistance = date.getUTCMonth() - displayed.getUTCMonth();
    const unit = yearDistance ? 'year' : 'month';
    const step = (yearDistance || monthDistance) > 0 ? 'next' : 'previous';
    const button = day || menu.querySelector('button[aria-label^="Go to ' + step + ' ' + unit + '"]');
    if (button) {
      request.step = month;
      button.click();
    }
  }

  function previewDate(date) {
    if (preview?.date !== date) {
      stopPreview();
      const frame = document.createElement('iframe');
      frame.className = 'enhanced-outlook-calendar-prefetch';
      frame.setAttribute('aria-hidden', 'true');
      frame.tabIndex = -1;
      frame.src = '/calendar/view/week';
      const request = {
        date, frame, step: '', failed: false,
        observer: new MutationObserver(queue)
      };
      preview = request;
      request.timeout = setTimeout(() => {
        if (preview !== request) return;
        request.failed = true;
        request.observer.disconnect();
        request.frame.remove();
        queue();
      }, 15000);
      frame.addEventListener('load', () => {
        if (preview !== request) return;
        const doc = frame.contentDocument;
        if (doc?.documentElement) {
          request.observer.observe(doc.documentElement, {
            childList: true, subtree: true, characterData: true, attributes: true,
            attributeFilter: ['data-column-date', 'aria-busy', 'aria-label', 'aria-selected', 'style']
          });
        }
        queue();
      });
      document.body.append(frame);
    }
    if (preview.failed) return null;
    const doc = preview.frame.contentDocument;
    if (!doc) return null;
    const source = getGrid(doc);
    if (!source) return null;

    const index = source.dates.indexOf(date);
    if (index !== -1) {
      preview.selectionDiffers = getCalendarSelection(doc) !== getCalendarSelection(document);
      if (preview.selectionDiffers) return null;
      clearTimeout(preview.timeout);
      return source.columns[index];
    }

    // Outlook doesn't put the selected week in its URL. Move the background
    // calendar using its own date controls while the visible grid stays put.
    moveToDate(doc, preview, source.dates);
    return null;
  }

  function findEvent(column, label, index) {
    return [...column.querySelectorAll(eventSelector)]
      .filter((event) => event.getAttribute('aria-label') === label)[index];
  }

  // Opening an event changes the path to /calendar/item while its grid stays on screen.
  function isTimedView() {
    return timedViewPath.test(location.pathname) ||
      (location.pathname.startsWith('/calendar/') && Boolean(mounted?.grid.isConnected));
  }

  function showNotice() {
    const note = mounted?.note;
    if (!note) return;
    note.textContent = 'Outlook couldn’t open this event. Try opening it on its date.';
    setTimeout(() => { note.textContent = ''; }, 4500);
  }

  function closeEvent() {
    if (!openedEvent) return;
    const { doc, frame, event, box, card, observer, timers, onWheel } = openedEvent;
    openedEvent = null;
    observer.disconnect();
    timers.forEach(clearTimeout);
    doc.removeEventListener('wheel', onWheel);
    // Outlook returns focus to its own event. Move it to the card before that event
    // goes back to its real position, so that focus can't scroll the calendar.
    if (doc.activeElement === event && card.isConnected) card.focus({ preventScroll: true });
    for (const property of ['translate', 'max-height', 'opacity', 'pointer-events']) {
      box.style.removeProperty(property);
    }
    if (frame) {
      frame.classList.remove('enhanced-outlook-calendar-open');
      frame.style.removeProperty('pointer-events');
      frame.setAttribute('aria-hidden', 'true');
    }
    queue();
  }

  function openEvent(date, label, index, card) {
    closeEvent();
    const view = getGrid(document);
    if (!view || !mounted) return;
    let source = view;
    let frame = null;
    if (!view.dates.includes(date) && preview?.date === date && !preview.failed) {
      frame = preview.frame;
      source = frame.contentDocument && getGrid(frame.contentDocument);
    }
    const column = source?.columns[source.dates.indexOf(date)];
    const event = column && findEvent(column, label, index);
    if (!event) {
      showNotice();
      return;
    }

    // Outlook positions its event card against the original event. Place that event,
    // unseen, over the part of the clicked card that is on screen. The preloaded
    // calendar has the same viewport, so its coordinates match.
    const doc = event.ownerDocument;
    const box = event.parentElement;
    const cardBox = card.getBoundingClientRect();
    const eventBox = event.getBoundingClientRect();
    const scrollerBox = view.scroller.getBoundingClientRect();
    const top = Math.max(cardBox.top, scrollerBox.top);
    const bottom = Math.min(cardBox.bottom, scrollerBox.bottom, mounted.body.getBoundingClientRect().bottom);
    box.style.translate = (cardBox.left - eventBox.left) + 'px ' + (top - eventBox.top) + 'px';
    box.style.maxHeight = Math.max(bottom - top, 1) + 'px';
    box.style.opacity = '0';
    box.style.pointerEvents = 'none';

    if (frame) {
      // Show only what Outlook opens above the preloaded calendar, not the calendar.
      const app = doc.getElementById('app');
      if (app) Object.assign(app.style, { opacity: '0', pointerEvents: 'none' });
      frame.classList.add('enhanced-outlook-calendar-open');
      frame.removeAttribute('aria-hidden');
    }

    const request = {
      doc, frame, event, box, card, timers: [], dates: view.dates.join(),
      observer: new MutationObserver(check),
      onWheel(wheel) {
        const callout = doc.querySelector('.ms-Callout');
        if (!frame || wheel.ctrlKey || wheel.metaKey || !callout || callout.contains(wheel.target) ||
            !timedViewPath.test(doc.location.pathname)) return;
        view.scroller.scrollBy({ left: wheel.deltaX, top: wheel.deltaY, behavior: 'instant' });
        // Outlook only closes its card for a key pressed on a control inside it.
        const control = callout.contains(doc.activeElement) ? doc.activeElement : callout.querySelector('button');
        (control || callout).dispatchEvent(new KeyboardEvent('keydown', {
          key: 'Escape', code: 'Escape', keyCode: 27, which: 27, bubbles: true, cancelable: true
        }));
      }
    };
    openedEvent = request;
    let shown = false;
    let closing;
    function check() {
      if (openedEvent !== request) return;
      const open = doc.querySelector(surfaceSelector) || !timedViewPath.test(doc.location.pathname);
      if (open) {
        shown = true;
        clearTimeout(closing);
        closing = null;
      } else if (shown && !closing) {
        // The card closes just before the full event form replaces it.
        closing = setTimeout(closeEvent, 250);
        request.timers.push(closing);
      }
      if (frame) frame.style.pointerEvents = shown && !open ? 'none' : '';
    }
    request.observer.observe(doc.body, { childList: true, subtree: true });
    request.timers.push(setTimeout(() => {
      if (shown) return;
      closeEvent();
      showNotice();
    }, 5000));
    doc.addEventListener('wheel', request.onWheel, { passive: true });
    event.focus({ preventScroll: true });
    event.click();
  }

  function readEvents(column) {
    const origin = column.getBoundingClientRect();
    const view = column.ownerDocument.defaultView;
    const relative = (value, total) => (100 * value / total) + '%';
    if (!origin.height || !origin.width) return [];
    const counts = new Map();
    return [...column.querySelectorAll(eventSelector)].flatMap((event) => {
      const eventBox = event.getBoundingClientRect();
      const style = view.getComputedStyle(event);
      const label = event.getAttribute('aria-label');
      const index = counts.get(label) || 0;
      counts.set(label, index + 1);
      if (eventBox.top - origin.top >= origin.height * endHour / 24) return [];
      const title = event.textContent.replace(/\p{Co}/gu, '').trim() || label.split(/,\s*(?=\d{1,2}:\d{2})/)[0];
      const accent = event.previousElementSibling;
      return [{
        title, label, index,
        top: relative(eventBox.top - origin.top, origin.height),
        height: relative(eventBox.height, origin.height),
        left: relative(eventBox.left - origin.left, origin.width),
        width: relative(eventBox.width, origin.width),
        background: style.backgroundColor, color: style.color,
        accent: accent ? view.getComputedStyle(accent).backgroundColor : style.color
      }];
    });
  }

  function renderCalendar(view, days) {
    const { grid, axis, dates, columns } = view;
    const axisParts = [...axis.children].filter((item) => item.style.top && item.style.position !== 'relative');
    const rows = [...grid.children].filter((item) => item !== mounted?.body && item.style.top && item.style.bottom && !item.children.length);
    const payload = days.map(({ date, source, status }) => ({
      date, status, events: source ? readEvents(source) : []
    }));
    const widths = columns.map((column) => column.style.flexBasis);
    const signature = JSON.stringify([endHour, dates, widths, payload, axisParts.map((part) => part.textContent)]);
    const canReuse = mounted?.grid === grid && mounted.axis === axis &&
      mounted.body.isConnected && mounted.times.isConnected;
    if (canReuse && mounted.signature === signature) return;

    const fragment = document.createDocumentFragment();
    for (const row of rows) fragment.append(row.cloneNode(false));
    for (const [index, day] of payload.entries()) {
      const column = document.createElement('div');
      column.className = 'enhanced-outlook-next-day-column';
      column.style.flexBasis = widths[index];
      const heading = document.createElement('div');
      heading.className = 'enhanced-outlook-next-day-date';
      heading.textContent = dateFormatter.format(new Date(day.date));
      column.append(heading);
      if (day.status) {
        const status = document.createElement('div');
        status.className = 'enhanced-outlook-next-day-status';
        status.textContent = day.status;
        column.append(status);
      }
      for (const event of day.events) {
        const card = document.createElement('button');
        card.type = 'button';
        card.className = 'enhanced-outlook-next-day-event';
        card.textContent = event.title;
        card.title = event.label;
        card.setAttribute('aria-label', event.label);
        card.addEventListener('click', () => openEvent(day.date, event.label, event.index, card));
        Object.assign(card.style, {
          top: event.top, height: event.height, left: event.left, width: event.width,
          backgroundColor: event.background, color: event.color, borderInlineStartColor: event.accent
        });
        column.append(card);
      }
      fragment.append(column);
    }

    if (!canReuse) {
      unmount();
      mounted = {
        grid, axis, body: makeExtension(grid, 'enhanced-outlook-next-day-grid'),
        times: makeExtension(axis, 'enhanced-outlook-next-day-times')
      };
      mounted.body.setAttribute('aria-label', 'Following day’s timed events');
      mounted.body.setAttribute('role', 'region');
      mounted.gridContent = makeExtension(mounted.body, 'enhanced-outlook-next-day-content');
      mounted.axisContent = makeExtension(mounted.times, 'enhanced-outlook-next-day-content');
      mounted.note = document.createElement('div');
      mounted.note.className = 'enhanced-outlook-next-day-notice';
      mounted.note.setAttribute('role', 'status');
      mounted.body.append(mounted.note);
      // The extension handles its own cards. Prevent Outlook's grid handlers from
      // interpreting a click or drag here as a time in the original day.
      for (const type of ['pointerdown', 'mousedown', 'click', 'dblclick', 'contextmenu']) {
        mounted.body.addEventListener(type, (event) => event.stopPropagation());
      }
      sizeObserver.observe(grid);
      sizeObserver.observe(axis);
    }
    mounted.signature = signature;
    for (const surface of [mounted.body, mounted.times]) {
      surface.style.setProperty('--enhanced-outlook-wrap-height', (endHour / 24 * 100) + '%');
      surface.style.setProperty('--enhanced-outlook-wrap-scale', 24 / endHour);
    }
    mounted.gridContent.replaceChildren(fragment);
    mounted.axisContent.replaceChildren(...axisParts.map((part) => part.cloneNode(true)));
  }

  function update() {
    const view = isTimedView() && getGrid(document);
    if (openedEvent) {
      // The opened event is out of position, so don't read it until it closes.
      if (view && view.dates.join() === openedEvent.dates) return;
      closeEvent();
    }
    if (!view) {
      unmount();
      stopPreview();
      return;
    }
    const dates = view.dates.map(nextDate);
    const missing = dates.find((date) => !view.dates.includes(date));
    if (!missing) stopPreview();
    const preloaded = missing ? previewDate(missing) : null;
    const days = dates.map((date) => {
      const source = view.columns[view.dates.indexOf(date)] || (date === missing ? preloaded : null);
      return {
        date, source,
        status: source ? '' : date !== missing || preview?.failed || preview?.selectionDiffers ? 'Events unavailable' : 'Loading events…'
      };
    });
    renderCalendar(view, days);
  }

  function updateRoute() {
    observer.disconnect();
    if (!enabled || !isTimedView()) {
      closeEvent();
      unmount();
      stopPreview();
      return;
    }
    observer.observe(document.documentElement, {
      childList: true, subtree: true, characterData: true, attributes: true,
      attributeFilter: ['data-column-date', 'aria-label', 'aria-selected', 'style']
    });
    queue();
  }

  return (active, cutoffHour) => {
    if (window.top !== window) return;
    const cutoff = Number.isInteger(cutoffHour) && cutoffHour >= 1 && cutoffHour <= 24 ? cutoffHour : 3;
    if (endHour !== cutoff) {
      endHour = cutoff;
      queue();
    }
    if (enabled === active) return;
    enabled = active;
    if (active) {
      window.navigation?.addEventListener('currententrychange', updateRoute);
      window.addEventListener('popstate', updateRoute);
    } else {
      window.navigation?.removeEventListener('currententrychange', updateRoute);
      window.removeEventListener('popstate', updateRoute);
      cancelAnimationFrame(frameRequest);
      frameRequest = 0;
    }
    updateRoute();
  };
})();
