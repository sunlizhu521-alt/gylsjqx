importScripts('vendor/xlsx.full.min.js', 'shipping-forecast-core.js');
self.onmessage = async ({data}) => {
  try {
    const bytes = await data.file.arrayBuffer();
    const book = XLSX.read(bytes, {type:'array', cellDates:false});
    self.postMessage({source:ShippingForecastCore.parse(book, data.kind, data.file.name)});
  } catch (error) {
    self.postMessage({error:error.message || '文件读取失败'});
  }
};
