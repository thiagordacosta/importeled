const panelPreview = (() => {
  const stage = document.getElementById('stage');
  const style = document.getElementById('panel').style;
  let angle, drag;
  function rotate(value) {
    angle = Math.min(180, Math.max(-180, Math.round(value)));
    stage.setAttribute('aria-valuenow', angle);
    stage.setAttribute('aria-valuetext', angle + '°');
    style.setProperty('--angle', angle + 'deg');
  }
  stage.onpointerdown = event => {
    if (!event.isPrimary || event.button !== 0) return;
    stage.setPointerCapture(event.pointerId);
    drag = {x: event.clientX, angle};
  };
  stage.onpointermove = event => {
    if (drag && event.isPrimary) rotate(drag.angle + (event.clientX - drag.x) * 360 / stage.clientWidth);
  };
  stage.onlostpointercapture = () => { drag = null; };
  stage.onkeydown = event => {
    const keys = {ArrowRight: angle + 10, ArrowLeft: angle - 10, Home: -180, End: 180};
    if (Object.hasOwn(keys, event.key)) {
      event.preventDefault();
      rotate(keys[event.key]);
    }
  };
  return {
    reset() { rotate(-25); },
    setModel(model, family) {
      const rental = family === 'rental_indoor';
      stage.dataset.type = rental ? 'rental' : 'fixed';
      stage.setAttribute('aria-label', rental ? 'Rotação do módulo Rental' : 'Rotação do módulo fixo');
      const dimensions = model.module_mm?.split('x').map(Number);
      style.setProperty('--ratio', dimensions ? dimensions[0] / dimensions[1] : 1);
      style.setProperty('--dot', Math.max(2, model.pitch * 1.15) + 'px');
      document.getElementById('panel-size').textContent = dimensions
        ? 'Módulo ' + dimensions.join(' × ') + ' mm' : 'Módulo Rental ilustrativo';
    }
  };
})();
