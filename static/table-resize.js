(function () {
  "use strict";

  function addColResizers(table) {
    var head = table.tHead ? table.tHead.rows[0] : table.rows[0];
    if (!head) return;
    Array.prototype.forEach.call(head.cells, function (cell) {
      if (cell.querySelector(".col-resizer")) return;
      var h = document.createElement("div");
      h.className = "col-resizer";
      cell.appendChild(h);
      h.addEventListener("mousedown", function (e) {
        e.preventDefault();
        e.stopPropagation();
        var startX = e.clientX;
        var startW = cell.getBoundingClientRect().width;
        function move(ev) {
          var w = Math.max(30, startW + (ev.clientX - startX));
          cell.style.width = w + "px";
        }
        function up() {
          document.removeEventListener("mousemove", move);
          document.removeEventListener("mouseup", up);
        }
        document.addEventListener("mousemove", move);
        document.addEventListener("mouseup", up);
      });
    });
  }

  function addRowResizers(table) {
    Array.prototype.forEach.call(table.rows, function (row) {
      var cell = row.cells[0];
      if (!cell || cell.querySelector(".row-resizer")) return;
      var h = document.createElement("div");
      h.className = "row-resizer";
      cell.appendChild(h);
      h.addEventListener("mousedown", function (e) {
        e.preventDefault();
        e.stopPropagation();
        var startY = e.clientY;
        var startH = row.getBoundingClientRect().height;
        function move(ev) {
          var ht = Math.max(20, startH + (ev.clientY - startY));
          row.style.height = ht + "px";
        }
        function up() {
          document.removeEventListener("mousemove", move);
          document.removeEventListener("mouseup", up);
        }
        document.addEventListener("mousemove", move);
        document.addEventListener("mouseup", up);
      });
    });
  }

  function setup(table) {
    if (table.getAttribute("data-resize") === "1") return;
    table.setAttribute("data-resize", "1");
    addColResizers(table);
    addRowResizers(table);
  }

  function init(root) {
    (root || document)
      .querySelectorAll("table.bill, table.report")
      .forEach(setup);
  }

  window.enableTableResize = init;
  if (document.readyState !== "loading") init();
  else document.addEventListener("DOMContentLoaded", function () { init(); });
})();