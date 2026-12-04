(function (root) {
  /**
   * Captures the exact formatted Daily Report table (#reportPaper) as a crisp high-DPI PNG image
   * without clipping horizontally on mobile screens.
   */
  async function exportReportAsImage(elementId, filename) {
    if (!root.html2canvas) {
      throw new Error('html2canvas library not loaded');
    }
    const target = document.getElementById(elementId);
    if (!target) {
      throw new Error('Report table element not found');
    }

    // Clone off-screen at full desktop A4 landscape width so mobile users also get a crystal-clear full-table PNG
    const cloneWrapper = document.createElement('div');
    cloneWrapper.style.position = 'fixed';
    cloneWrapper.style.left = '-99999px';
    cloneWrapper.style.top = '0';
    cloneWrapper.style.width = '1440px';
    cloneWrapper.style.background = '#ffffff';
    cloneWrapper.style.padding = '24px';
    cloneWrapper.style.zIndex = '-1';

    const cloned = target.cloneNode(true);
    cloned.style.width = '100%';
    cloned.style.overflow = 'visible';
    cloned.classList.add('exporting-image');
    cloneWrapper.appendChild(cloned);
    document.body.appendChild(cloneWrapper);

    try {
      const canvas = await root.html2canvas(cloneWrapper, {
        scale: 2,
        backgroundColor: '#ffffff',
        useCORS: true,
        logging: false,
        windowWidth: 1500
      });

      const blob = await new Promise(resolve => canvas.toBlob(resolve, 'image/png'));
      if (!blob) throw new Error('Failed to generate PNG image');
      root.ConcreteLabExcel.downloadBlob(blob, filename || `Concrete-Report-${Date.now()}.png`);
    } finally {
      document.body.removeChild(cloneWrapper);
    }
  }

  root.ConcreteLabImage = {
    exportReportAsImage
  };
})(window);
