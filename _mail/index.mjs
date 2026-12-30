import snapshot from './projects.generated.mjs';
import {handle,scheduled} from './worker.mjs';

export default {
  fetch(request,env){
    return handle(request,env,snapshot);
  },
  scheduled(event,env,ctx){
    ctx.waitUntil(scheduled(event,env));
  }
};
