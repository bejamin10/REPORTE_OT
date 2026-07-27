  function renderGauge(canvas, value, maxValue) {
    const scale = 2;

    canvas.width = 180 * scale;
    canvas.height = 100 * scale;
    canvas.style.width = "240px";
    canvas.style.height = "130px";

    const gaugeTicks = {
      id: 'gaugeTicks',
      afterDraw(chart) {
        const { ctx } = chart;

        const meta = chart.getDatasetMeta(0).data[0];
        const centerX = meta.x;
        const centerY = meta.y;
        const radius = meta.outerRadius;

        ctx.save();
        ctx.font = "520 20px Arial";
        ctx.fillStyle = "#333";
        ctx.textAlign = "center";

        // 0.00 (lado izquierdo)
        ctx.fillText("0.0", centerX - radius + 28, centerY);

        // 100.00 (lado derecho)
        ctx.fillText(maxValue.toFixed(1), centerX + radius - 28, centerY);

        ctx.restore();
      }
    };
    //version beta
    //let gaugeColor = "#c73129"; // rojo por defecto

    //if (value >= 70) {
    //  gaugeColor = "#34da5d"; // verde
    //}
    //else if (value >= 50) {
    //  gaugeColor = "#f1dd74"; // amarillo
    //}

    new Chart(canvas.getContext("2d"), {
      type: "doughnut",
      data: {
        datasets: [{
          data: [value, maxValue - value],
          backgroundColor: [
            "#1E90FF",
            //gaugeColor,
            "#F0F0F0"
          ],
          borderWidth: 0
        }]
      },
      options: {
        responsive: false,
        animation: false,
        circumference: 180,
        rotation: 270,
        cutout: "68%",
        plugins: {
          legend: { display: false },
          tooltip: { enabled: false }
        }
      },
      plugins: [gaugeTicks]
    });
  }

  window.onload = function () {

    const canvases = document.querySelectorAll(".gauge");

    canvases.forEach(c => {
      const val = parseFloat(c.dataset.score || 0);
      const maxValue = parseFloat(c.dataset.max || 105.0);
      renderGauge(c, val, maxValue);
    });


    setTimeout(() => {
      document.querySelectorAll(".gauge").forEach(canvas => {
        const img = document.createElement("img");
        img.src = canvas.toDataURL("image/png", 1.0);
        img.style.width = "240px";
        img.style.height = "130px";
        canvas.parentNode.replaceChild(img, canvas);
      });

      document.body.setAttribute("data-chart-ready", "true");

    }, 1500); 
  };