import snapshot from './projects.generated.mjs';
import {handle} from './worker.mjs';

export default {
  fetch(request,env){
    return handle(request,env,snapshot);
  }
};
